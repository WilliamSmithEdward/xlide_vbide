using System.Text;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Cursor over a UIA text range used to assemble Immediate window contents in chunks when the
/// provider caps single <c>GetText</c> calls (VBE7 truncates around 1022-1024 characters).
/// </summary>
public interface IImmediateTextCursor : IDisposable
{
    /// <summary>Advances the chunk's End endpoint forward by up to <paramref name="units"/> character units.</summary>
    bool TryExtendEnd(int units, out int moved);

    /// <summary>
    /// Advances the chunk's End endpoint forward by up to <paramref name="lines"/> line units
    /// (<c>TextUnit_Line</c>). Advancing by whole lines avoids splitting 2-byte DBCS characters
    /// across chunk boundaries on CP932 and other DBCS locales (#528).
    /// </summary>
    bool TryExtendEndByLine(int lines, out int moved)
    {
        moved = 0;
        return false;
    }

    /// <summary>Collapses the chunk's End endpoint back to its Start endpoint so a smaller chunk can be retried.</summary>
    bool TryResetEndToStart() => false;

    /// <summary>Reads the current chunk's raw text without stripping trailing NUL characters.</summary>
    bool TryGetText(out string text);

    /// <summary>
    /// Steps the chunk's Start endpoint backward by 1 character unit. Used to recover when VBE7's
    /// provider leaves Start stranded on a line-break boundary where <c>GetText</c> returns empty.
    /// </summary>
    bool TryStepStartBackOne();

    /// <summary>Compares the chunk's End endpoint against the document range's End endpoint.</summary>
    bool TryCompareEndToDocumentEnd(out int comparison);

    /// <summary>Moves the chunk's Start endpoint up to its current End endpoint for the next chunk.</summary>
    bool TryAdvanceStartToEnd();
}

/// <summary>
/// Assembles a full Immediate window reading from an initial single-call <c>GetText</c> sample and
/// a chunked UIA text cursor, working around VBE7's per-call truncation cap and empty-chunk
/// line-break boundary defect (#458).
/// </summary>
public static class ImmediateChunkReader
{
    /// <summary>
    /// Single-call <c>GetText</c> responses strictly below this length are returned directly.
    /// VBE7 caps single <c>GetText</c> calls around 1022-1024 characters (and can omit the
    /// trailing NUL at 1022), so 1000 leaves safe headroom below any provider truncation.
    /// </summary>
    public const int FastPathLimit = 1000;

    /// <summary>
    /// Character units requested per chunk. Each UIA character unit expands to at most two UTF-16
    /// chars (<c>\r\n</c> or a surrogate pair), so 500 units plus at most one recovered <c>\r\n</c>
    /// stays at or below 1002 chars, strictly beneath VBE7's per-call <c>GetText</c> cap.
    /// </summary>
    public const int ChunkUnits = 500;

    /// <summary>
    /// Line units requested per chunk when advancing by whole lines (<c>TextUnit_Line</c>).
    /// Whole-line chunking guarantees that chunk boundaries always land on ASCII line breaks
    /// (<c>\r\n</c>) instead of splitting 2-byte DBCS characters on locales such as Japanese
    /// CP932 (#528).
    /// </summary>
    public const int LineChunkUnits = 16;

    /// <summary>Upper bound on assembled text length so a stuck cursor cannot loop unboundedly.</summary>
    public const int MaxTotalLength = 1024 * 1024;

    /// <summary>
    /// Truncates a UIA <c>GetText</c> BSTR at the first NUL character (<c>'\0'</c>).
    /// On DBCS Windows locales (such as Japanese CP932), VBE7 sizes the returned BSTR using the
    /// ANSI/DBCS byte length rather than the UTF-16 character count, leaving trailing garbage chars
    /// after the terminating NUL (#522).
    /// </summary>
    public static string TruncateAtNul(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        var nul = text.IndexOf('\0');
        return nul >= 0 ? text[..nul] : text;
    }

    /// <summary>
    /// Returns <paramref name="initialRaw"/> directly when it is safely below VBE7's truncation
    /// threshold; otherwise reads the whole document via <paramref name="createCursor"/>,
    /// recovering from VBE7's empty-chunk line-break boundary bug and rejecting incomplete reads.
    /// </summary>
    public static string? ReadAll(string initialRaw, Func<IImmediateTextCursor?> createCursor)
    {
        ArgumentNullException.ThrowIfNull(initialRaw);
        ArgumentNullException.ThrowIfNull(createCursor);

        if (initialRaw.Length < FastPathLimit)
        {
            var nul = initialRaw.IndexOf('\0');
            return nul >= 0 && nul + 1 < initialRaw.Length ? initialRaw[..(nul + 1)] : initialRaw;
        }

        using var cursor = createCursor();

        if (cursor is null)
        {
            return null;
        }

        var minExpectedLength = TruncateAtNul(initialRaw).Length;
        var all = new StringBuilder(Math.Max(initialRaw.Length, ChunkUnits));
        var isFirstChunk = true;

        while (all.Length < MaxTotalLength)
        {
            if (!TryReadNextChunk(cursor, out var rawPart, out var compared))
            {
                return null;
            }

            // VBE7's ITextRangeProvider::GetText drops the trailing \r\n when a chunk's End lands
            // directly on a line break, and then returns S_OK with empty text ("\0" in-process or
            // "" out-of-process) once the next chunk's Start is copied from that endpoint. Stepping
            // Start back one character unit lands on the omitted \r\n and recovers the entire chunk
            // losslessly without duplication (#458).
            var trimmed = TruncateAtNul(rawPart);

            if (trimmed.Length == 0)
            {
                if (isFirstChunk || !cursor.TryStepStartBackOne() || !cursor.TryGetText(out var recovered))
                {
                    return null;
                }

                trimmed = TruncateAtNul(recovered);
            }

            isFirstChunk = false;

            if (trimmed.Length == 0 && compared < 0)
            {
                // A mid-buffer chunk still produced no text after boundary recovery; discard the
                // reading rather than committing a gapped baseline in Poll().
                return null;
            }

            all.Append(trimmed);

            if (compared >= 0)
            {
                if (all.Length < minExpectedLength)
                {
                    return null;
                }

                return all
                    .Append('\0')
                    .ToString();
            }

            if (!cursor.TryAdvanceStartToEnd())
            {
                return null;
            }
        }

        return null;
    }

    private static readonly int[] LineBatchSizes = [LineChunkUnits, 4, 1];

    /// <summary>
    /// Advances the cursor's End endpoint and reads the chunk text, preferring whole-line units
    /// (<c>TextUnit_Line</c>) so DBCS characters are never split across chunk boundaries (#528).
    /// Shrinks the line batch if long lines approach VBE7's truncation cap, and falls back to
    /// character units when a single line exceeds <see cref="FastPathLimit"/> or when the cursor
    /// does not support line units.
    /// </summary>
    private static bool TryReadNextChunk(IImmediateTextCursor cursor, out string rawPart, out int compared)
    {
        foreach (var batch in LineBatchSizes)
        {
            if (!cursor.TryExtendEndByLine(batch, out var movedLines) || movedLines <= 0)
            {
                break;
            }

            if (!cursor.TryGetText(out rawPart) || !cursor.TryCompareEndToDocumentEnd(out compared))
            {
                rawPart = string.Empty;
                compared = 0;
                return false;
            }

            if (rawPart.Length < FastPathLimit)
            {
                return true;
            }

            // Those lines approached VBE7's per-call GetText cap; rewind End to Start and try a
            // smaller line batch (or character units if a single line is over FastPathLimit).
            if (!cursor.TryResetEndToStart())
            {
                return true;
            }
        }

        if (!cursor.TryExtendEnd(ChunkUnits, out var moved) || moved <= 0)
        {
            rawPart = string.Empty;
            compared = 0;
            return false;
        }

        if (!cursor.TryGetText(out rawPart))
        {
            compared = 0;
            return false;
        }

        return cursor.TryCompareEndToDocumentEnd(out compared);
    }
}
