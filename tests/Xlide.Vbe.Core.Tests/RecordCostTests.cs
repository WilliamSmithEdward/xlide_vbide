using System;
using System.Diagnostics;
using System.Linq;
using Xlide.Vbe.Core.Changes;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// What recording a change costs, at the size where it could hurt.
///
/// RECORDING IS ON THE WRITE PATH. Every write hands the log the module's whole text before and
/// after, and the log keeps texts by content - which means hashing both. At VBA's per-module
/// ceiling that is about 3.8 MB hashed per write, and this product has twice learned what a
/// whole-text operation costs when it lands somewhere that runs often.
///
/// It is fine, measured: about 2.7 ms at the ceiling, scaling linearly with the text, and writes
/// are flushed when typing stops rather than per keystroke - so this is paid at the rate a
/// developer finishes thoughts. The bound below is loose enough not to fail on a slow machine and
/// tight enough to notice the shape changing, which is what it is for.
/// </summary>
public sealed class RecordCostTests
{
    private static readonly DateTimeOffset Noon = new(2026, 8, 22, 12, 0, 0, TimeSpan.Zero);

    private static string ModuleOf(int lines) =>
        string.Join(
            "\r\n",
            Enumerable
                .Range(0, lines)
                .Select(at => $"    Debug.Print \"line {at} of a module that is {lines} long\"")
        );

    [Fact]
    public void RecordingACeilingSizedModuleStaysOffTheWritePath()
    {
        // A REFERENCE MEASURED ON THIS MACHINE, because the claim is about the SHAPE of the cost
        // and a wall-clock ceiling measures the runner instead. The absolute bound was 25 ms for
        // work that takes under three here, and CI answered 26.11 ms on a shared runner and went
        // red over a change-log path nothing had touched in weeks (2026-09-06). The sibling test
        // below had already learned this and bounds itself the same way.
        var reference = PerWriteMilliseconds(ModuleOf(2_000));

        // 64,802 lines is VBA's own per-module ceiling, so this is the worst case that exists,
        // and about thirty-two times the reference text.
        var each = PerWriteMilliseconds(ModuleOf(64_802));

        // Linear in the text means about 32x the reference; the multiple allows three times that
        // for a runner whose small measurement was mostly fixed overhead. What it refuses is the
        // shape changing - anything quadratic in the text lands near a thousand times over.
        //
        // The floor is what decides on a machine fast enough that the reference rounds to
        // nothing, and it is set where a shared runner cannot trip it: the figure here is under
        // three milliseconds, CI has answered twenty-six, and a regression worth failing over is
        // the whole-text operation landing somewhere that runs per keystroke, which is hundreds.
        var bound = Math.Max(60, reference * 96);
        Assert.True(
            each < bound,
            $"recording a 3.8 MB module took {each:F2} ms per write against a bound of "
                + $"{bound:F2} ms, from a 118 KB reference at {reference:F2} ms"
        );
    }

    /// <summary>What one recorded write of this text costs, warmed first so the figure is the work.</summary>
    private static double PerWriteMilliseconds(string text)
    {
        var next = $"{text}\r\n    ' one more";
        var log = new ChangeLog();
        log.Record("Massive", ChangeKind.Written, text, next, "claude", Noon);

        var clock = Stopwatch.StartNew();

        for (var at = 0; at < 20; at++)
        {
            log.Record("Massive", ChangeKind.Written, text, next + at, "claude", Noon.AddSeconds(at));
        }

        clock.Stop();
        return clock.Elapsed.TotalMilliseconds / 20;
    }

    [Fact]
    public void TheCostFollowsTheTextRatherThanTheHistory()
    {
        // THE SHAPE THAT WOULD HURT is a cost that grows with how much the log already holds,
        // because that turns a long session into a slow editor. Keeping texts by content means
        // hashing one text, not walking the ones already kept - and this is what says so: two
        // hundred rounds in, a write costs what it cost at the start.
        var text = ModuleOf(2_000);
        var log = new ChangeLog();

        var early = Stopwatch.StartNew();

        for (var at = 0; at < 20; at++)
        {
            log.Record("M", ChangeKind.Written, text, $"{text}{at}", "claude", Noon.AddSeconds(at));
        }

        early.Stop();

        for (var round = 0; round < 200; round++)
        {
            log.Record("M", ChangeKind.Written, text, $"{text}filler{round}", "claude", Noon.AddMinutes(round));
            log.Close(
                null,
                Noon
                    .AddMinutes(round)
                    .AddSeconds(1)
            );
        }

        // THE BEST OF THREE, because the late figure is one stopwatch window on a shared machine
        // and a pause inside it is not the code: a hosted runner answered 2.8 ms at the start and
        // 59.2 ms late, once, on a commit that had not touched the log (2026-12-04), and twelve
        // runs here never came near. A pause only ever adds, so the least of three windows is the
        // work. A cost that really grows with the history is in all three.
        var late = double.MaxValue;

        for (var sample = 0; sample < 3; sample++)
        {
            var window = Stopwatch.StartNew();

            for (var at = 0; at < 20; at++)
            {
                log.Record(
                    "M",
                    ChangeKind.Written,
                    text,
                    $"{text}late{sample}x{at}",
                    "claude",
                    Noon
                        .AddHours(9 + sample)
                        .AddSeconds(at)
                );
            }

            window.Stop();
            late = Math.Min(late, window.Elapsed.TotalMilliseconds);
        }

        // Generous, because these are milliseconds on a shared machine. What it refuses is the
        // late writes costing several times the early ones, which is what growth with history
        // would look like.
        Assert.True(
            late < Math.Max(50, early.Elapsed.TotalMilliseconds * 6),
            $"twenty writes cost {early.Elapsed.TotalMilliseconds:F1} ms at the start and "
                + $"{late:F1} ms after 200 rounds, the best of three"
        );
    }
}
