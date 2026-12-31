namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Short-lived cache for host <c>Workbook.Saved</c> reads with a post-save settle window.
///
/// VBE7's <c>Save</c> command is posted asynchronously onto Excel's message loop, so reading
/// <c>Workbook.Saved</c> immediately after dispatching Save can still observe <c>false</c>.
/// Caching that pre-save <c>false</c> for 500 ms stalled all subsequent 16 ms resync polls
/// until the TTL expired (#658). While inside the post-save settle window, <c>false</c> answers
/// are not cached so the first poll tick after Excel finishes saving clears the unsaved dot
/// immediately, whereas <c>true</c> answers cache normally.
/// </summary>
public sealed class WorkbookSavedCache
{
    public const long DefaultTtlMilliseconds = 500;
    public const long SaveSettleWindowMilliseconds = 2_000;
    private readonly long _ttlMs;
    private readonly long _settleWindowMs;
    private readonly Dictionary<string, (bool? Saved, long AtMs)> _entries = new(StringComparer.OrdinalIgnoreCase);
    private long _settleUntilMs;

    public WorkbookSavedCache(
        long ttlMilliseconds = DefaultTtlMilliseconds,
        long settleWindowMilliseconds = SaveSettleWindowMilliseconds
    )
    {
        _ttlMs = Math.Max(0, ttlMilliseconds);
        _settleWindowMs = Math.Max(0, settleWindowMilliseconds);
    }

    /// <summary>True while a recently dispatched Save is still settling.</summary>
    public bool IsSettlingSave(long nowMs) => nowMs < _settleUntilMs;

    /// <summary>
    /// Clears cached answers and opens the post-save settle window so immediate pre-save
    /// <c>Saved = false</c> reads do not poison subsequent resync polls.
    /// </summary>
    public void NoteSaveRequested(long nowMs)
    {
        _entries.Clear();
        var deadline = nowMs + _settleWindowMs;

        if (deadline > _settleUntilMs)
        {
            _settleUntilMs = deadline;
        }
    }

    /// <summary>Drops one workbook's cached answer, or all cached answers when <paramref name="display"/> is null or empty.</summary>
    public void Invalidate(string? display = null)
    {
        if (string.IsNullOrEmpty(display))
        {
            _entries.Clear();
            return;
        }

        _entries.Remove(display);
    }

    /// <summary>Drops cached entries for workbooks that are no longer open.</summary>
    public void ForgetOutside(IReadOnlySet<string> liveDisplays)
    {
        ArgumentNullException.ThrowIfNull(liveDisplays);

        foreach (var name in _entries.Keys
            .Where(name => !liveDisplays.Contains(name))
            .ToList())
        {
            _entries.Remove(name);
        }
    }

    /// <summary>Returns a fresh cached answer when one is valid at <paramref name="nowMs"/>.</summary>
    public bool TryGet(string display, long nowMs, out bool? saved)
    {
        if (_entries.TryGetValue(display, out var entry) && nowMs - entry.AtMs < _ttlMs)
        {
            if (entry.Saved == false && nowMs < _settleUntilMs)
            {
                _entries.Remove(display);
                saved = null;
                return false;
            }

            saved = entry.Saved;
            return true;
        }

        saved = null;
        return false;
    }

    /// <summary>
    /// Stores a live <c>Workbook.Saved</c> reading, refusing to cache <c>false</c> while the
    /// post-save settle window is open.
    /// </summary>
    public void Store(string display, bool? saved, long nowMs)
    {
        if (saved == false && nowMs < _settleUntilMs)
        {
            _entries.Remove(display);
            return;
        }

        _entries[display] = (saved, nowMs);
    }
}
