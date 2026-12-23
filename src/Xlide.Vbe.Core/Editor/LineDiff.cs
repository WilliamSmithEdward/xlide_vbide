namespace Xlide.Vbe.Core.Editor;

/// <summary>What a write turned out to be, once the two texts have been compared.</summary>
public enum LineChange
{
    /// <summary>The module already holds this text. Nothing to write, nothing to check.</summary>
    Identical,

    /// <summary>One run of lines differs; <see cref="LineDiff"/> says which and what goes there.</summary>
    Window,

    /// <summary>Too much moved to call it an edit. The caller replaces the module wholesale.</summary>
    Wholesale
}

/// <summary>
/// The run of lines that differs between two versions of a module's text, expressed the way the
/// host's editor takes it: a one-based line to start at, how many lines to remove, and the text
/// to put there.
///
/// WHY THIS IS NOT A SPLIT. The obvious way to find this is to split both texts into lines and
/// walk the arrays, and that is what the shim did. On a 64,802-line module each split is 64,802
/// strings and a 518KB array - two of them per write, both past the large object heap threshold,
/// so every pause in typing pushed the host's heap toward a generation-2 collection. Twelve
/// write-backs of one line moved the managed heap from 171MB to 273MB and cost two full
/// collections in six seconds (measured 2026-08-21).
///
/// So the comparison walks the two strings line by line over spans, and allocates only the
/// window it is going to write - a few hundred characters for the edit a person actually made.
///
/// LINE BY LINE, NOT CHARACTER BY CHARACTER, and that is not a detail: the editing surface sends
/// LF and the host's editor stores CRLF, so a comparison that read the ending as content would
/// find every line changed and rewrite whole modules - which is the ten to seventeen second
/// freeze this is all trying to avoid.
/// </summary>
/// <param name="Change">Whether there is anything to write, and in what shape.</param>
/// <param name="At">One-based line the window starts at.</param>
/// <param name="Removing">How many of the module's lines the window replaces.</param>
/// <param name="Inserting">
/// How many lines go there. NOT the same question as whether <paramref name="Text"/> is empty:
/// one empty line is a line, and reading it as nothing to insert loses the blank line at the end
/// of a text that ends with an ending - which is how most files on disk end (2026-08-21, caught
/// by module-sync comparing an import through the dialog against the same import through the
/// route, byte for byte).
/// </param>
/// <param name="Text">The lines to insert, joined with CRLF. Empty when the window only removes.</param>
/// <param name="Removed">What those lines held before, so a refused insert can be put back.</param>
/// <param name="TotalLines">How many lines the module should hold once the window is written.</param>
public readonly record struct LineDiff(
    LineChange Change,
    int At,
    int Removing,
    int Inserting,
    string Text,
    string Removed,
    int TotalLines
)
{
    /// <summary>
    /// Compares two versions of a module's text without splitting either.
    /// </summary>
    /// <param name="largestWindow">
    /// Past this many lines on either side the change is not an edit any more and the caller
    /// replaces the module outright. NOT because that is no slower: the editor charges for every
    /// line it is handed, so a window is never dearer than the replacement (measured 2026-09-09,
    /// lessons 78), and the cap is only where a paste stops being an edit.
    /// </param>
    public static LineDiff Between(string baseline, string text, int largestWindow)
    {
        ArgumentNullException.ThrowIfNull(baseline);
        ArgumentNullException.ThrowIfNull(text);

        // THE COMMON CASE FIRST, and it is common: a write-back whose text has not moved is what
        // every pause in typing produces once the module is already up to date. One vectorised
        // comparison answers it, where walking the lines to reach the same conclusion costs two
        // passes over both texts - 1.49MB each - and put 35ms back on every write (measured
        // 2026-08-21, after the walk replaced the split).
        if (string.Equals(baseline, text, StringComparison.Ordinal))
        {
            return new LineDiff(LineChange.Identical, 0, 0, 0, string.Empty, string.Empty, CountLines(text));
        }

        // MOST WRITES ARE ONE LINE IN A LARGE MODULE, and finding that by walking lines is a
        // step per unchanged line: 64,700 of them for an edit near the top, which measured
        // 123-187ms of host thread per write. The scan below finds the same window with
        // vectorised comparisons over the whole string and no per-line step at all.
        //
        // It can be fooled, and that is why it is allowed to decline: the two texts may spell
        // their line endings differently - the surface sends LF, the editor stores CRLF - and a
        // character comparison then finds nothing in common. It answers null in that case, and
        // the line walk below, which reads endings as endings, gives the real answer.
        if (ByCharacters(baseline, text, largestWindow) is { } quick)
        {
            return quick;
        }

        var oldTotal = CountLines(baseline);
        var newTotal = CountLines(text);

        // The shared head, a line at a time. `oldAt` and `newAt` come out holding the offset of
        // the first line that differs, which is where the window begins.
        var oldAt = 0;
        var newAt = 0;
        var prefix = 0;

        while (
            prefix < oldTotal
            && prefix < newTotal
            && TryLine(baseline, oldAt, out var oldStart, out var oldEnd, out var oldNext)
            && TryLine(text, newAt, out var newStart, out var newEnd, out var newNext)
            && baseline
                .AsSpan(oldStart, oldEnd - oldStart)
                .SequenceEqual(text.AsSpan(newStart, newEnd - newStart))
        )
        {
            oldAt = oldNext;
            newAt = newNext;
            prefix++;
        }

        if (prefix == oldTotal && prefix == newTotal)
        {
            return new LineDiff(LineChange.Identical, 0, 0, 0, string.Empty, string.Empty, newTotal);
        }

        // And the shared tail, from the back, never crossing into the head.
        var oldBlock = baseline.Length;
        var newBlock = text.Length;
        var oldTailStart = baseline.Length;
        var newTailStart = text.Length;
        var suffix = 0;

        while (
            prefix + suffix < oldTotal
            && prefix + suffix < newTotal
            && TryLineBack(baseline, oldBlock, out var oldStart, out var oldEnd, out var oldPrevious)
            && TryLineBack(text, newBlock, out var newStart, out var newEnd, out var newPrevious)
            && baseline
                .AsSpan(oldStart, oldEnd - oldStart)
                .SequenceEqual(text.AsSpan(newStart, newEnd - newStart))
        )
        {
            oldBlock = oldPrevious;
            newBlock = newPrevious;
            oldTailStart = oldStart;
            newTailStart = newStart;
            suffix++;
        }

        var removing = oldTotal - prefix - suffix;
        var inserting = newTotal - prefix - suffix;

        if (removing > largestWindow || inserting > largestWindow)
        {
            return new LineDiff(LineChange.Wholesale, 0, 0, 0, string.Empty, string.Empty, newTotal);
        }

        return new LineDiff(
            LineChange.Window,
            prefix + 1,
            removing,
            inserting,
            inserting == 0 ? string.Empty : Crlf(text[newAt..newTailStart], suffix > 0),
            removing == 0 ? string.Empty : Crlf(baseline[oldAt..oldTailStart], suffix > 0),
            newTotal
        );
    }

    /// <summary>
    /// Every run of lines that differs, as windows in the BASELINE's numbering, ascending - to be
    /// written from the last to the first, so that none moves the lines an earlier one is
    /// addressed by. Empty when the texts agree; null when the change is too much to be edits
    /// and the module is better replaced.
    ///
    /// <see cref="Between"/> is the whole answer while the change is one window, which is what a
    /// pause in typing produces. It called everything else a replacement, and a replacement makes
    /// the host's editor take the whole module again: measured 2026-09-09, two one-line edits far
    /// apart cost 330ms at 4,500 lines, 1.3 seconds at 11,000 and 30 seconds at VBA's ceiling,
    /// against 17 to 200ms for one edit - and two edits far apart is what a rename, a declaration
    /// with its use, a replace-all or an agent's write produces. So the middle between the common
    /// head and tail is split at ANCHORS, lines that occur exactly once on each side in the same
    /// order (patience diff's idea), and what lies between consecutive anchors is a window of its
    /// own once its own head and tail are trimmed. A gap no anchor can split that is still too
    /// big for a window, or more windows than <paramref name="mostWindows"/>, is the replacement
    /// it always was.
    ///
    /// This path splits both texts into lines, the allocation <see cref="Between"/> exists to
    /// avoid, and pays it only once the one-window answer has failed - the rare write, never the
    /// typing pause.
    /// </summary>
    public static IReadOnlyList<LineDiff>? Windows(string baseline, string text, int largestWindow, int mostWindows)
    {
        var one = Between(baseline, text, largestWindow);

        if (one.Change == LineChange.Identical)
        {
            return [];
        }

        if (one.Change == LineChange.Window)
        {
            return [one];
        }

        var old = Lines(baseline);
        var now = Lines(text);
        var hunks = new List<(int OldStart, int OldEnd, int NewStart, int NewEnd)>();

        if (
            !Hunks(old, now, 0, old.Length, 0, now.Length, largestWindow, mostWindows, hunks, 0)
            || hunks.Count > mostWindows
        )
        {
            return null;
        }

        var windows = new List<LineDiff>(hunks.Count);

        foreach (var (oldStart, oldEnd, newStart, newEnd) in hunks)
        {
            windows.Add(
                new LineDiff(
                    LineChange.Window,
                    oldStart + 1,
                    oldEnd - oldStart,
                    newEnd - newStart,
                    newEnd > newStart ? string.Join("\r\n", now, newStart, newEnd - newStart) : string.Empty,
                    oldEnd > oldStart ? string.Join("\r\n", old, oldStart, oldEnd - oldStart) : string.Empty,
                    now.Length
                )
            );
        }

        return windows;
    }

    /// <summary>The lines of a text, endings off, counted as <see cref="CountLines"/> counts them.</summary>
    private static string[] Lines(string text)
    {
        var lines = text.Split('\n');

        for (var i = 0; i < lines.Length; i++)
        {
            if (lines[i].EndsWith('\r'))
            {
                lines[i] = lines[i][..^1];
            }
        }

        return lines;
    }

    /// <summary>
    /// The differing runs between old[oldStart..oldEnd) and now[newStart..newEnd), appended in
    /// order. False when a run too big for a window cannot be split at an anchor.
    /// </summary>
    private static bool Hunks(
        string[] old,
        string[] now,
        int oldStart,
        int oldEnd,
        int newStart,
        int newEnd,
        int largestWindow,
        int mostWindows,
        List<(int OldStart, int OldEnd, int NewStart, int NewEnd)> hunks,
        int depth
    )
    {
        if (hunks.Count > mostWindows)
        {
            return false;
        }

        while (oldStart < oldEnd && newStart < newEnd && old[oldStart] == now[newStart])
        {
            oldStart++;
            newStart++;
        }

        while (oldEnd > oldStart && newEnd > newStart && old[oldEnd - 1] == now[newEnd - 1])
        {
            oldEnd--;
            newEnd--;
        }

        if (oldStart == oldEnd && newStart == newEnd)
        {
            return true;
        }

        if (oldEnd - oldStart <= largestWindow && newEnd - newStart <= largestWindow)
        {
            hunks.Add((oldStart, oldEnd, newStart, newEnd));
            return hunks.Count <= mostWindows;
        }

        // Every level below splits at an anchor, so the depth is the number of anchors nested on
        // one path; a text that needs more than this many is not one anybody edited by hand.
        if (depth >= 64)
        {
            return false;
        }

        var anchors = Anchors(old, now, oldStart, oldEnd, newStart, newEnd);

        if (anchors.Count == 0)
        {
            return false;
        }

        var (fromOld, fromNew) = (oldStart, newStart);

        foreach (var (atOld, atNew) in anchors)
        {
            if (!Hunks(old, now, fromOld, atOld, fromNew, atNew, largestWindow, mostWindows, hunks, depth + 1))
            {
                return false;
            }

            fromOld = atOld + 1;
            fromNew = atNew + 1;
        }

        return Hunks(old, now, fromOld, oldEnd, fromNew, newEnd, largestWindow, mostWindows, hunks, depth + 1);
    }

    /// <summary>
    /// Lines that occur exactly once on each side of the ranges, paired, in the longest sequence
    /// that keeps the same order on both sides - the lines an edit did not move.
    /// </summary>
    private static List<(int Old, int New)> Anchors(
        string[] old,
        string[] now,
        int oldStart,
        int oldEnd,
        int newStart,
        int newEnd
    )
    {
        var oldSeen = new Dictionary<string, int>(StringComparer.Ordinal);

        for (var i = oldStart; i < oldEnd; i++)
        {
            oldSeen[old[i]] = oldSeen.TryGetValue(old[i], out var seen) ? seen + 1 : 1;
        }

        var newSeen = new Dictionary<string, int>(StringComparer.Ordinal);
        var newAt = new Dictionary<string, int>(StringComparer.Ordinal);

        for (var j = newStart; j < newEnd; j++)
        {
            newSeen[now[j]] = newSeen.TryGetValue(now[j], out var seen) ? seen + 1 : 1;
            newAt[now[j]] = j;
        }

        // Candidates in old order; the longest increasing run of their new positions is the set
        // that agrees on both sides.
        var candidates = new List<(int Old, int New)>();

        for (var i = oldStart; i < oldEnd; i++)
        {
            var line = old[i];

            if (oldSeen[line] == 1 && newSeen.TryGetValue(line, out var count) && count == 1)
            {
                candidates.Add((i, newAt[line]));
            }
        }

        if (candidates.Count == 0)
        {
            return candidates;
        }

        var tails = new List<int>();
        var before = new int[candidates.Count];
        var tailIndex = new List<int>();

        for (var c = 0; c < candidates.Count; c++)
        {
            var value = candidates[c].New;
            var lo = 0;
            var hi = tails.Count;

            while (lo < hi)
            {
                var mid = (lo + hi) / 2;

                if (tails[mid] < value)
                {
                    lo = mid + 1;
                }

                else
                {
                    hi = mid;
                }
            }

            before[c] = lo > 0 ? tailIndex[lo - 1] : -1;

            if (lo == tails.Count)
            {
                tails.Add(value);
                tailIndex.Add(c);
            }

            else
            {
                tails[lo] = value;
                tailIndex[lo] = c;
            }
        }

        var anchors = new List < (int Old, int New) > (tails.Count);

        for (var c = tailIndex[^1]; c >= 0; c = before[c])
        {
            anchors.Add(candidates[c]);
        }

        anchors.Reverse();
        return anchors;
    }

    /// <summary>
    /// The window found by comparing CHARACTERS, backed off to whole lines - or null when what
    /// that finds is too big to be an edit, which is both the genuinely-wholesale case and the
    /// case where the two texts disagree about how a line ends.
    /// </summary>
    private static LineDiff? ByCharacters(string baseline, string text, int largestWindow)
    {
        var head = baseline
            .AsSpan()
            .CommonPrefixLength(text.AsSpan());

        if (
            head < baseline.Length
            && head < text.Length
            && ((baseline[head] == '\r' && text[head] == '\n') || (baseline[head] == '\n' && text[head] == '\r'))
        )
        {
            return null;
        }

        // Pure whole-line append or delete at EOF: keep the untouched last line outside the window
        // so breakpoints on it survive and break-mode edits do not touch a preceding End Sub.
        if (head == baseline.Length && TryNewlineStep(text, head, baseline, out var afterAppendBreak))
        {
            var appended = LinesIn(text, afterAppendBreak, text.Length);

            if (appended > largestWindow)
            {
                return null;
            }

            return new LineDiff(
                LineChange.Window,
                NewlinesIn(text, 0, afterAppendBreak) + 1,
                0,
                appended,
                Crlf(text[afterAppendBreak..], separated: false),
                string.Empty,
                CountLines(text)
            );
        }

        if (head == text.Length && TryNewlineStep(baseline, head, text, out var afterDeleteBreak))
        {
            var deleted = LinesIn(baseline, afterDeleteBreak, baseline.Length);

            if (deleted > largestWindow)
            {
                return null;
            }

            return new LineDiff(
                LineChange.Window,
                NewlinesIn(baseline, 0, afterDeleteBreak) + 1,
                deleted,
                0,
                string.Empty,
                Crlf(baseline[afterDeleteBreak..], separated: false),
                CountLines(text)
            );
        }

        // Back off the shared prefix to a whole-line boundary BEFORE scanning the shared tail.
        // Shared leading indentation on the differing line must stay available to the tail scan,
        // otherwise the tail stops short and swallows the unchanged line below into the window.
        var start = LineStartAt(baseline, head);

        // The shared tail, scanned backwards in fixed 4,096-character vectorised chunks so each
        // matching tail character is read at most once instead of O(N log N) across the suffix.
        const int TailChunkSize = 4096;
        var maxTail = Math.Min(baseline.Length, text.Length) - start;
        var tail = 0;

        while (tail < maxTail)
        {
            var chunk = Math.Min(TailChunkSize, maxTail - tail);
            var oldChunk = baseline.AsSpan(baseline.Length - tail - chunk, chunk);
            var newChunk = text.AsSpan(text.Length - tail - chunk, chunk);

            if (oldChunk.SequenceEqual(newChunk))
            {
                tail += chunk;
                continue;
            }

            for (var i = chunk - 1; i >= 0; i--)
            {
                if (oldChunk[i] != newChunk[i])
                {
                    break;
                }

                tail++;
            }

            break;
        }

        var oldTail = baseline.Length - tail;
        var newTail = text.Length - tail;

        if (
            tail > 0
            && baseline[oldTail] == '\n'
            && text[newTail] == '\n'
            && (oldTail > 0 && baseline[oldTail - 1] == '\r') != (newTail > 0 && text[newTail - 1] == '\r')
        )
        {
            return null;
        }

        // Advance to the next line boundary only when the shared tail starts mid-line on either
        // side. When both sides already land on a line start, that line is completely unchanged
        // and stays outside the window.
        int oldEnd;
        int newEnd;

        if (tail > 0 && IsLineStart(baseline, oldTail) && IsLineStart(text, newTail))
        {
            oldEnd = oldTail;
            newEnd = newTail;
        }

        else
        {
            oldEnd = Math.Max(start, LineEndAt(baseline, oldTail));
            newEnd = Math.Max(start, LineEndAt(text, newTail));
        }

        var removing = LinesIn(baseline, start, oldEnd);
        var inserting = LinesIn(text, start, newEnd);

        if (removing > largestWindow || inserting > largestWindow)
        {
            return null;
        }

        var separated = newEnd < text.Length;
        return new LineDiff(
            LineChange.Window,
            NewlinesIn(text, 0, start) + 1,
            removing,
            inserting,
            inserting == 0 ? string.Empty : Crlf(text[start..newEnd], separated),
            removing == 0 ? string.Empty : Crlf(baseline[start..oldEnd], oldEnd < baseline.Length),
            CountLines(text)
        );
    }

    private static bool IsLineStart(string text, int at) => at == 0 || text[at - 1] == '\n';

    private static bool TryNewlineStep(string longer, int at, string shorter, out int next)
    {
        if (at < longer.Length)
        {
            if (longer[at] == '\r' && at + 1 < longer.Length && longer[at + 1] == '\n')
            {
                next = at + 2;
                return true;
            }

            if (longer[at] == '\n' && (at == 0 || shorter[at - 1] != '\r'))
            {
                next = at + 1;
                return true;
            }
        }

        next = 0;
        return false;
    }

    /// <summary>Where the line containing an offset begins.</summary>
    private static int LineStartAt(string text, int at)
    {
        if (at <= 0)
        {
            return 0;
        }

        var ending = text.LastIndexOf('\n', Math.Min(at, text.Length) - 1);
        return ending < 0 ? 0 : ending + 1;
    }

    /// <summary>Where the line containing an offset ends, meaning where the next one begins.</summary>
    private static int LineEndAt(string text, int at)
    {
        if (at >= text.Length)
        {
            return text.Length;
        }

        var ending = text.IndexOf('\n', Math.Max(at, 0));
        return ending < 0 ? text.Length : ending + 1;
    }

    /// <summary>
    /// Lines between two line boundaries. A run that reaches the end of the text carries one more
    /// than its endings, because the text's last line has no ending after it - the same
    /// convention <see cref="CountLines"/> counts by.
    /// </summary>
    private static int LinesIn(string text, int from, int to) =>
        NewlinesIn(text, from, to) + (to == text.Length ? 1 : 0);

    private static int NewlinesIn(string text, int from, int to) =>
        to <= from
            ? 0
            : text
                .AsSpan(from, to - from)
                .Count('\n');

    /// <summary>
    /// The line beginning at <paramref name="at"/>, as the half-open range of its content with
    /// the ending left off, and where the next line begins. False when the offset is past the
    /// end - a text ending in a newline has one more line after it, and that line is empty.
    /// </summary>
    private static bool TryLine(string text, int at, out int start, out int end, out int next)
    {
        start = end = next = -1;

        if (at > text.Length)
        {
            return false;
        }

        start = at;
        var ending = text.IndexOf('\n', at);

        if (ending < 0)
        {
            end = text.Length;
            next = text.Length + 1;
            return true;
        }

        end = ending > at && text[ending - 1] == '\r' ? ending - 1 : ending;
        next = ending + 1;
        return true;
    }

    /// <summary>
    /// The last line of <c>text[0..blockEnd)</c>, and where the block before it ends - with that
    /// line's ending left off, so the next call reads the line before rather than an empty one.
    /// </summary>
    private static bool TryLineBack(string text, int blockEnd, out int start, out int end, out int previous)
    {
        start = end = previous = -1;

        if (blockEnd <= 0)
        {
            return false;
        }

        if (text[blockEnd - 1] == '\n')
        {
            // The block ends with an ending, so its last line is the empty one after it.
            start = blockEnd;
            end = blockEnd;
            previous = blockEnd - 1;

            if (previous > 0 && text[previous - 1] == '\r')
            {
                previous--;
            }

            return true;
        }

        var ending = text.LastIndexOf('\n', blockEnd - 1);
        start = ending + 1;
        end = blockEnd;
        previous = ending < 0 ? 0 : ending;

        if (previous > 0 && text[previous - 1] == '\r')
        {
            previous--;
        }

        return true;
    }

    /// <summary>
    /// How many lines a text is, counted the way splitting it would: a trailing ending leaves an
    /// empty line after it, and an empty text is one empty line.
    ///
    /// Public because it is also how a whole-module write knows what the editor added to it.
    /// </summary>
    public static int CountLines(string text) =>
        text
            .AsSpan()
            .Count('\n')
            + 1;

    /// <summary>
    /// A window as the host's editor takes it: CRLF between lines, and nothing after the last
    /// one - InsertLines reads a trailing ending as one more empty line.
    /// </summary>
    /// <param name="separated">
    /// Whether a line follows the window in the text it was cut from. When one does, the slice
    /// ends with the ending that SEPARATES them, and that ending is not part of the window. When
    /// none does, the slice runs to the end of the text - and a trailing ending there is the
    /// separator before the empty LAST line, which IS part of the window. Trimming it in that
    /// case cost the blank line at the end of every imported file: the same import through the
    /// dialog and through the route left modules differing by two characters, which is what
    /// module-sync compares (2026-08-21).
    /// </param>
    private static string Crlf(string window, bool separated)
    {
        var trimmed = window;

        if (separated && trimmed.EndsWith('\n'))
        {
            trimmed = trimmed[..^1];

            if (trimmed.EndsWith('\r'))
            {
                trimmed = trimmed[..^1];
            }
        }

        return trimmed.ReplaceLineEndings("\r\n");
    }
}
