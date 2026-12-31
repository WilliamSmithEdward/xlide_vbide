using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class WorkbookSavedCacheTests
{
    [Fact]
    public void CachesFreshReadingsWithinTtlAndExpiresAtBoundary()
    {
        var cache = new WorkbookSavedCache(ttlMilliseconds: 500, settleWindowMilliseconds: 2000);

        cache.Store("Book1.xlsm", false, nowMs: 1000);

        Assert.True(cache.TryGet("book1.xlsm", nowMs: 1499, out var cached));
        Assert.False(cached);

        Assert.False(cache.TryGet("Book1.xlsm", nowMs: 1500, out _));
    }

    [Fact]
    public void DoesNotCacheFalseDuringPostSaveSettleWindow()
    {
        var cache = new WorkbookSavedCache(ttlMilliseconds: 500, settleWindowMilliseconds: 2000);

        cache.Store("Book1.xlsm", false, nowMs: 1000);
        cache.NoteSaveRequested(nowMs: 1100);

        Assert.True(cache.IsSettlingSave(nowMs: 1100));
        Assert.False(cache.TryGet("Book1.xlsm", nowMs: 1100, out _));

        // Immediate pre-save poll reads Saved = false before Excel runs the posted Save command.
        cache.Store("Book1.xlsm", false, nowMs: 1105);

        // Next 16ms resync poll must bypass the cache rather than stalling 500ms on stale false.
        Assert.False(cache.TryGet("Book1.xlsm", nowMs: 1121, out _));

        // Once Excel finishes saving and Saved = true is observed, cache true normally.
        cache.Store("Book1.xlsm", true, nowMs: 1121);
        Assert.True(cache.TryGet("Book1.xlsm", nowMs: 1200, out var saved));
        Assert.True(saved);
    }

    [Fact]
    public void ResumesCachingFalseAfterSettleWindowExpires()
    {
        var cache = new WorkbookSavedCache(ttlMilliseconds: 500, settleWindowMilliseconds: 2000);

        cache.NoteSaveRequested(nowMs: 1000);
        Assert.False(cache.IsSettlingSave(nowMs: 3000));

        cache.Store("Book1.xlsm", false, nowMs: 3000);
        Assert.True(cache.TryGet("Book1.xlsm", nowMs: 3100, out var cached));
        Assert.False(cached);
    }

    [Fact]
    public void InvalidatesSingleDisplayAllDisplaysAndClosedWorkbooks()
    {
        var cache = new WorkbookSavedCache(ttlMilliseconds: 500, settleWindowMilliseconds: 2000);

        cache.Store("Book1.xlsm", true, nowMs: 1000);
        cache.Store("Book2.xlsm", false, nowMs: 1000);

        cache.Invalidate("BOOK1.XLSM");
        Assert.False(cache.TryGet("Book1.xlsm", nowMs: 1100, out _));
        Assert.True(cache.TryGet("Book2.xlsm", nowMs: 1100, out var book2));
        Assert.False(book2);

        cache.Store("Book1.xlsm", true, nowMs: 1100);
        cache.ForgetOutside(new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Book1.xlsm" });
        Assert.True(cache.TryGet("Book1.xlsm", nowMs: 1200, out _));
        Assert.False(cache.TryGet("Book2.xlsm", nowMs: 1200, out _));

        cache.Invalidate();
        Assert.False(cache.TryGet("Book1.xlsm", nowMs: 1200, out _));
    }
}
