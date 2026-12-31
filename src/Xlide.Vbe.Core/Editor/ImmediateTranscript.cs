namespace Xlide.Vbe.Core.Editor;

/// <summary>Separates native command echo from output without trimming printed whitespace.</summary>
public static class ImmediateTranscript
{
    /// <summary>
    /// The VBE Immediate window keeps roughly 200 lines in a ring buffer and trims a chunk
    /// (leaving ~140-150 lines) when it rolls over. When a macro prints more than that in a
    /// single run (blocking the host UI thread so polling cannot run mid-run), every previous
    /// line rolls out and there is zero overlap with <c>previous</c>. Treating a full-buffer
    /// replacement at or above this line count as new output keeps bursty Debug.Print traces
    /// visible instead of silently dropping them (#304), while small non-overlapping rewrites
    /// still adopt the baseline without replaying.
    /// </summary>
    internal const int FullBufferRolloverLines = 100;

    /// <summary>
    /// High-water line count at which XLIDE proactively clears the hidden native VBE7 Immediate
    /// window after mirroring its output. VBE7 caps its Immediate window at ~200 lines; once all
    /// ~199 lines fill with identical or repeating output (such as repeated <c>Debug.Print 15</c>),
    /// every subsequent print evicts an identical line from the top and leaves the buffer
    /// byte-for-byte unchanged, making pure diff polling blind. Keeping light sessions below this
    /// threshold untouched preserves recent buffer content for Native Immediate popout and probes.
    /// </summary>
    public const int CompactLineWatermark = 140;

    /// <summary>
    /// Single-poll burst threshold above which post-poll auto-compaction waits for
    /// <see cref="IdleBurstCompactMs"/> before clearing the hidden native buffer, so immediate
    /// post-burst reads (e.g. a 200-line burst inspection) still see the full burst while
    /// incremental printing compacts right away and idle bursts compact shortly afterwards.
    /// </summary>
    public const int BurstDeferLineThreshold = 100;

    /// <summary>Idle duration after a large burst before auto-compacting a near-full native buffer.</summary>
    public const long IdleBurstCompactMs = 4000;

    /// <summary>True when the hidden native Immediate window should be cleared before starting execution.</summary>
    public static bool ShouldCompactBeforeExecution(int seenLineCount) => seenLineCount >= CompactLineWatermark;

    /// <summary>
    /// True when <see cref="ImmediateReader"/> should clear the hidden native buffer immediately
    /// after delivering newly polled output (incremental fill reaching the watermark).
    /// </summary>
    public static bool ShouldAutoCompactAfterPoll(int seenLineCount, int addedLineCount) =>
        seenLineCount >= CompactLineWatermark && addedLineCount < BurstDeferLineThreshold;

    /// <summary>
    /// True when an idle near-full native buffer (for example after a 200-line burst from an
    /// external Excel button) has settled long enough to clear safely.
    /// </summary>
    public static bool ShouldAutoCompactOnIdle(int seenLineCount, long idleMilliseconds) =>
        seenLineCount >= CompactLineWatermark && idleMilliseconds >= IdleBurstCompactMs;

    /// <summary>New output, including when the native window discards its oldest lines.</summary>
    public static string? Added(string previous, string current)
    {
        ArgumentNullException.ThrowIfNull(previous);
        ArgumentNullException.ThrowIfNull(current);

        if (current.StartsWith(previous, StringComparison.Ordinal))
        {
            return current[previous.Length..];
        }

        // The buffer rolls by whole lines. The first matching suffix is the longest overlap;
        // searching only line boundaries avoids mistaking part of a value for retained history.
        var at = previous.IndexOf('\n');

        while (at >= 0 && at + 1 < previous.Length)
        {
            var retained = previous.AsSpan(at + 1);

            if (
                current
                    .AsSpan()
                    .StartsWith(retained, StringComparison.Ordinal)
            )
            {
                return current[retained.Length..];
            }

            at = previous.IndexOf('\n', at + 1);
        }

        if (CountLines(current) >= FullBufferRolloverLines)
        {
            return current;
        }

        return null; // Cleared or rewritten: adopt the baseline without replaying old output.
    }

    /// <summary>
    /// Splits newly appended Immediate window output into individual display lines while
    /// preserving genuine blank lines produced by <c>Debug.Print ""</c>, bare <c>Debug.Print</c>,
    /// or consecutive <c>vbCrLf</c> sequences (#532).
    /// </summary>
    public static IReadOnlyList<string> SplitLines(string addition, bool previousEndedWithNewline = true)
    {
        ArgumentNullException.ThrowIfNull(addition);

        if (addition.Length == 0)
        {
            return [];
        }

        var slice = addition.AsSpan();

        // When the previous baseline did not end with a newline (e.g. a trailing `;` print or a
        // single-CRLF snapshot whose final break Normalise stripped), one leading line break in
        // `addition` only separates the previous line from the new output and is not a blank line.
        if (!previousEndedWithNewline)
        {
            if (slice.StartsWith("\r\n", StringComparison.Ordinal))
            {
                slice = slice[2..];
            }

            else if (slice.StartsWith("\n", StringComparison.Ordinal))
            {
                slice = slice[1..];
            }

            if (slice.Length == 0)
            {
                return [];
            }
        }

        // Every completed Debug.Print line carries a trailing "\r\n". Strip one trailing line
        // terminator so "USA\r\n" yields ["USA"], "USA\r\n\r\nJapan\r\n" yields ["USA", "", "Japan"],
        // and a standalone blank print ("\r\n") yields [""].
        if (slice.EndsWith("\r\n", StringComparison.Ordinal))
        {
            slice = slice[..^2];
        }

        else if (slice.EndsWith("\n", StringComparison.Ordinal))
        {
            slice = slice[..^1];
        }

        var lines = new List<string>();
        var start = 0;

        for (var i = 0; i < slice.Length; i++)
        {
            if (slice[i] == '\n')
            {
                var end = i > start && slice[i - 1] == '\r' ? i - 1 : i;
                lines.Add(slice[start..end].ToString());
                start = i + 1;
            }
        }

        var tailEnd = slice.Length > start && slice[^1] == '\r' ? slice.Length - 1 : slice.Length;
        lines.Add(slice[start..tailEnd].ToString());
        return lines;
    }

    public static int CountLines(string text)
    {
        if (text.Length == 0)
        {
            return 0;
        }

        var lines = 1;

        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '\n')
            {
                lines++;
            }
        }

        return lines;
    }

    /// <summary>
    /// Extracts the output emitted after <paramref name="marker"/> and distinguishes a silent
    /// statement (<paramref name="hadOutput"/> is <see langword="false"/>, e.g. <c>n = 20</c>)
    /// from a statement that explicitly printed an empty line (<paramref name="hadOutput"/> is
    /// <see langword="true"/>, e.g. <c>? ""</c> or <c>Debug.Print ""</c>).
    /// </summary>
    public static bool TryOutput(string? transcript, string marker, out string output, out bool hadOutput)
    {
        ArgumentException.ThrowIfNullOrEmpty(marker);

        output = string.Empty;
        hadOutput = false;

        if (transcript is null)
        {
            return false;
        }

        var at = transcript.IndexOf(marker + "\r\n", StringComparison.Ordinal);

        if (at < 0)
        {
            return false;
        }

        var slice = transcript[(at + marker.Length + 2)..];

        // On DBCS locales (e.g. Japanese CP932), VBE7's UIA GetText can leave trailing garbage
        // characters after the terminating NUL (#522). Truncate right after the first NUL before
        // checking the canonical "\r\n\0" caret-line terminator.
        var nul = slice.IndexOf('\0');

        if (nul >= 0 && nul + 1 < slice.Length)
        {
            slice = slice[..(nul + 1)];
        }

        // Silent break-mode statements (such as `n = 20`) produce no output line after the
        // command's own "\r\n", leaving only the terminating NUL of the blank caret line (#528).
        if (slice == "\0")
        {
            return true;
        }

        // The accessibility provider appends the blank caret line and a NUL, including when
        // the printed value is empty. Remove that furniture, then one output line terminator.
        if (!slice.EndsWith("\r\n\0", StringComparison.Ordinal))
        {
            return false;
        }

        slice = slice[..^3];
        output = slice.EndsWith("\r\n", StringComparison.Ordinal) ? slice[..^2] : slice;
        hadOutput = true;
        return true;
    }

    /// <summary>
    /// True when <paramref name="line"/> carries XLIDE's own internal evaluation marker
    /// (<c>'xlide:&lt;32-hex&gt;</c>), which must never be mirrored into the visible Immediate pane (#551).
    /// </summary>
    public static bool ContainsInternalMarker(string? line)
    {
        if (string.IsNullOrEmpty(line))
        {
            return false;
        }

        const string prefix = "'xlide:";
        const int guidHexLength = 32;
        var index = 0;

        while ((index = line.IndexOf(prefix, index, StringComparison.OrdinalIgnoreCase)) >= 0)
        {
            var hexStart = index + prefix.Length;

            if (hexStart + guidHexLength <= line.Length)
            {
                var allHex = true;

                for (var i = 0; i < guidHexLength; i++)
                {
                    if (!char.IsAsciiHexDigit(line[hexStart + i]))
                    {
                        allHex = false;
                        break;
                    }
                }

                var afterHex = hexStart + guidHexLength;

                if (allHex && (afterHex == line.Length || char.IsWhiteSpace(line[afterHex])))
                {
                    return true;
                }
            }

            index += prefix.Length;
        }

        return false;
    }

    public static string? Output(string? transcript, string marker) =>
        TryOutput(transcript, marker, out var output, out _) ? output : null;
}
