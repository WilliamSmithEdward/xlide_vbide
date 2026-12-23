namespace Xlide.Vbe.Core.Scm;

/// <summary>What the pane needs of one change-log round to suggest a commit message.</summary>
/// <param name="Label">The round's label, or null when nobody labelled it.</param>
/// <param name="Entries">
/// Each module the round touched: what happened, its name, and its earlier name for a rename.
/// </param>
public sealed record RoundSummary(
    string Author,
    string? Label,
    IReadOnlyList<(string Kind, string Module, string? From)> Entries
);

/// <summary>
/// A commit message from the change log, so an agent's work becomes a reviewable commit.
/// </summary>
public static class CommitMessage
{
    /// <summary>The most a subject line should carry; git shows more, nobody reads more.</summary>
    private const int MostCharacters = 200;

    /// <summary>
    /// A suggestion from the rounds since the last commit, newest first. When any round is
    /// labelled, the distinct labels joined by "; " - a label is what the author said the work
    /// was, which beats anything derived. Otherwise per author, "author: Written Ledger, Added
    /// Foo (was Bar)", each module once per author with the strongest word for what happened to
    /// it. Empty when there are no rounds. One line, never longer than 200 characters.
    /// </summary>
    public static string Suggest(IReadOnlyList<RoundSummary> rounds)
    {
        ArgumentNullException.ThrowIfNull(rounds);

        var labels = new List<string>();

        foreach (var round in rounds)
        {
            var label = OneLine(round.Label);

            if (label.Length > 0 && !labels.Contains(label, StringComparer.OrdinalIgnoreCase))
            {
                labels.Add(label);
            }
        }

        var line = labels.Count > 0 ? string.Join("; ", labels) : string.Join("; ", ByAuthor(rounds));

        if (line.Length <= MostCharacters)
        {
            return line;
        }

        return line[..(MostCharacters - 3)].TrimEnd() + "...";
    }

    private static IEnumerable<string> ByAuthor(IReadOnlyList<RoundSummary> rounds)
    {
        // Keep authors in newest-first order as rounds arrive, while folding each author's
        // module history chronologically from oldest (rounds.Count - 1) to newest (0).
        var authors = new List<(string Author, List<Touched> Modules)>();

        foreach (var round in rounds)
        {
            var author = OneLine(round.Author);

            if (!authors.Exists(one => Same(one.Author, author)))
            {
                authors.Add((author, []));
            }
        }

        for (var r = rounds.Count - 1; r >= 0; r--)
        {
            var round = rounds[r];
            var author = OneLine(round.Author);
            var at = authors.FindIndex(one => Same(one.Author, author));
            var modules = authors[at].Modules;

            for (var e = 0; e < round.Entries.Count; e++)
            {
                var (rawKind, rawModule, rawFrom) = round.Entries[e];
                var module = OneLine(rawModule);
                var kind = OneLine(rawKind);
                var kindUpper = kind.ToUpperInvariant();
                var cleanFrom = OneLine(rawFrom);
                var from = cleanFrom.Length > 0 && !Same(cleanFrom, module) ? cleanFrom : null;

                if (kindUpper == "RENAMED" && cleanFrom.Length > 0 && Same(cleanFrom, module))
                {
                    continue;
                }

                var already = FindMatchingModule(modules, module, from, kindUpper);

                if (already < 0)
                {
                    modules.Add(new Touched(module, kind, kindUpper, from, r, e));
                    continue;
                }

                var held = modules[already];
                var newestRound = r < held.NewestRound ? r : held.NewestRound;
                var newestEntry = r < held.NewestRound ? e : held.NewestEntry;

                if (held.KindUpper == "ADDED" && kindUpper == "REMOVED")
                {
                    modules.RemoveAt(already);
                    continue;
                }

                var settledUpper = SettleKind(held.KindUpper, kindUpper);
                var settledKind = settledUpper is "ADDED" or "REMOVED" or "WRITTEN" or "RENAMED"
                    ? settledUpper
                    : (kind.Length > 0 ? kind : held.Kind);

                var rawSettledFrom = held.KindUpper == "ADDED" ? held.From : held.From ?? from;
                var settledFrom = rawSettledFrom is not null && !Same(rawSettledFrom, module) ? rawSettledFrom : null;

                if (settledUpper == "RENAMED" && settledFrom is null && (held.From is not null || cleanFrom.Length > 0))
                {
                    modules.RemoveAt(already);
                    continue;
                }

                modules[already] = new Touched(
                    module,
                    settledKind,
                    settledUpper,
                    settledFrom,
                    newestRound,
                    newestEntry
                );
            }
        }

        foreach (var (author, modules) in authors)
        {
            if (modules.Count == 0)
            {
                continue;
            }

            modules.Sort(
                static (a, b) => a.NewestRound != b.NewestRound
                    ? a.NewestRound.CompareTo(b.NewestRound)
                    : a.NewestEntry.CompareTo(b.NewestEntry)
            );
            yield return $"{author}: {string.Join(", ", modules.Select(Describe))}";
        }
    }

    private static int FindMatchingModule(List<Touched> modules, string module, string? from, string kindUpper)
    {
        if (from is not null && kindUpper != "ADDED")
        {
            for (var i = modules.Count - 1; i >= 0; i--)
            {
                if (modules[i].KindUpper != "REMOVED" && Same(modules[i].Module, from))
                {
                    return i;
                }
            }

            return -1;
        }

        for (var i = modules.Count - 1; i >= 0; i--)
        {
            if (modules[i].KindUpper != "REMOVED" && Same(modules[i].Module, module))
            {
                return i;
            }
        }

        for (var i = modules.Count - 1; i >= 0; i--)
        {
            if (Same(modules[i].Module, module))
            {
                return i;
            }
        }

        return -1;
    }

    private static string SettleKind(string previousUpper, string nextUpper) => (previousUpper, nextUpper) switch
    {
        ("REMOVED", "ADDED") => "WRITTEN",
        ("REMOVED", "WRITTEN") => "WRITTEN",
        (_, "REMOVED") => "REMOVED",
        ("ADDED", _) => "ADDED",
        (_, "ADDED") => "ADDED",
        ("WRITTEN", _) or (_, "WRITTEN") => "WRITTEN",
        ("RENAMED", _) or (_, "RENAMED") => "RENAMED",
        _ => nextUpper.Length > 0 ? nextUpper : previousUpper
    };

    private static string Describe(Touched touched)
    {
        // "written" on the wire, "Written" from the enum: one spelling on the way out.
        var kind = OneLine(touched.Kind);
        var word = kind.Length == 0
            ? string.Empty
            : char.ToUpperInvariant(kind[0]) + kind[1..].ToLowerInvariant() + " ";
        var from = touched.From is { Length: > 0 } was ? $" (was {OneLine(was)})" : string.Empty;
        return $"{word}{OneLine(touched.Module)}{from}";
    }

    private static bool Same(string left, string right) =>
        string.Equals(left, right, StringComparison.OrdinalIgnoreCase);

    private static string OneLine(string? text) =>
        (text ?? string.Empty)
            .Replace("\r\n", " ", StringComparison.Ordinal)
            .Replace('\n', ' ')
            .Replace('\r', ' ')
            .Trim();

    private sealed record Touched(
        string Module,
        string Kind,
        string KindUpper,
        string? From,
        int NewestRound,
        int NewestEntry
    );
}
