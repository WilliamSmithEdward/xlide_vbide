using Xlide.Vbe.Core.Hosting;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class HostHangWatchdogPolicyTests
{
    private static HostWatchdogSample Sample(
        long nowMs,
        bool frameVisible = true,
        bool frameHung = false,
        bool frameResponsive = true,
        bool frameEnabled = true,
        string? activePhase = null,
        string? activeDetail = null,
        long phaseElapsedMs = 0,
        string? lastPhase = null,
        string? lastDetail = null,
        long lastPhaseAgeMs = -1,
        bool heartbeatExpected = true,
        long heartbeatAgeMs = 100,
        int marshalDepth = 0,
        long marshalLastDrainAgeMs = 100,
        long marshalLastEnqueueAgeMs = 100,
        string? debugMode = "design",
        string? shownModule = "ReadSQLData"
    ) =>
        new(
            NowMs: nowMs,
            FrameVisible: frameVisible,
            FrameHung: frameHung,
            FrameResponsive: frameResponsive,
            FrameEnabled: frameEnabled,
            ActivePhase: activePhase,
            ActiveDetail: activeDetail,
            PhaseElapsedMs: phaseElapsedMs,
            LastPhase: lastPhase,
            LastDetail: lastDetail,
            LastPhaseAgeMs: lastPhaseAgeMs,
            HeartbeatExpected: heartbeatExpected,
            HeartbeatAgeMs: heartbeatAgeMs,
            MarshalDepth: marshalDepth,
            MarshalLastDrainAgeMs: marshalLastDrainAgeMs,
            MarshalLastEnqueueAgeMs: marshalLastEnqueueAgeMs,
            DebugMode: debugMode,
            ShownModule: shownModule
        );

    [Fact]
    public void HealthyAndNormalModalDialogDoNotTriggerWatchdog()
    {
        var policy = new HostHangWatchdogPolicy();

        // Normal modal dialog (such as Tools -> References): frame is disabled but still pumps.
        for (
            long t = 0;
            t <= 60_000;
            t += 1_000
        )
        {
            var decision = policy.Evaluate(
                Sample(t, frameEnabled: false, frameResponsive: true, frameHung: false, heartbeatAgeMs: t)
            );
            Assert.False(decision.ShouldLogStall);
            Assert.False(decision.ShouldLogRecovery);
        }
    }

    [Fact]
    public void UnresponsiveFrameTriggersAfterThresholdAndRecovers()
    {
        var policy = new HostHangWatchdogPolicy();

        // Transient 4s unresponsive spike stays below 5s threshold.
        for (
            long t = 1_000;
            t <= 5_000;
            t += 1_000
        )
        {
            var d = policy.Evaluate(Sample(t, frameResponsive: false));
            Assert.False(d.ShouldLogStall);
            Assert.False(d.ShouldLogRecovery);
        }

        // At 6,000ms (5,000ms elapsed since t=1,000ms), first report fires.
        var fired = policy.Evaluate(Sample(6_000, frameResponsive: false));
        Assert.True(fired.ShouldLogStall);
        Assert.Equal(HostWatchdogKind.Unresponsive, fired.Kind);
        Assert.Equal(5_000, fired.StallDurationMs);
        Assert.Equal(1, fired.ReportIndex);

        // Next tick within repeat interval is suppressed.
        var suppressed = policy.Evaluate(Sample(10_000, frameResponsive: false));
        Assert.False(suppressed.ShouldLogStall);

        // Recovery logs once when responsive again.
        var recovered = policy.Evaluate(Sample(12_000, frameResponsive: true));
        Assert.True(recovered.ShouldLogRecovery);
        Assert.Equal(HostWatchdogKind.Unresponsive, recovered.Kind);
        Assert.Equal(11_000, recovered.StallDurationMs);

        // Subsequent healthy tick logs nothing.
        var steady = policy.Evaluate(Sample(13_000, frameResponsive: true));
        Assert.False(steady.ShouldLogStall);
        Assert.False(steady.ShouldLogRecovery);
    }

    [Fact]
    public void IsHungAppWindowReportsImmediatelyWithoutWaitingExtraThreshold()
    {
        var policy = new HostHangWatchdogPolicy();

        var d = policy.Evaluate(Sample(2_000, frameHung: true, frameResponsive: false));
        Assert.True(d.ShouldLogStall);
        Assert.Equal(HostWatchdogKind.Unresponsive, d.Kind);
        Assert.Equal(1, d.ReportIndex);
    }

    [Fact]
    public void RepeatReportsAreRateLimitedAndCappedPerEpisode()
    {
        var policy = new HostHangWatchdogPolicy(
            unresponsiveThresholdMs: 5_000,
            repeatReportIntervalMs: 10_000,
            maxReportsPerEpisode: 3
        );

        var logged = new List<HostWatchdogDecision>();

        for (long t = 0; t <= 60_000; t += 1_000)
        {
            var d = policy.Evaluate(Sample(t, frameHung: true, frameResponsive: false));

            if (d.ShouldLogStall)
            {
                logged.Add(d);
            }
        }

        Assert.Equal(3, logged.Count);
        Assert.Equal([1, 2, 3], [.. logged.Select(x => x.ReportIndex)]);

        // After recovery, a fresh episode starts back at report 1.
        Assert.True(policy.Evaluate(Sample(61_000, frameHung: false, frameResponsive: true)).ShouldLogRecovery);
        var nextEpisode = policy.Evaluate(Sample(62_000, frameHung: true, frameResponsive: false));
        Assert.True(nextEpisode.ShouldLogStall);
        Assert.Equal(1, nextEpisode.ReportIndex);
    }

    [Fact]
    public void LongPhaseEscalatesImmediatelyToUnresponsive()
    {
        var policy = new HostHangWatchdogPolicy();

        var longPhase = policy.Evaluate(
            Sample(20_000, activePhase: "write", activeDetail: "ReadSQLData", phaseElapsedMs: 10_000)
        );
        Assert.True(longPhase.ShouldLogStall);
        Assert.Equal(HostWatchdogKind.LongPhase, longPhase.Kind);
        Assert.Equal(1, longPhase.ReportIndex);

        var escalated = policy.Evaluate(
            Sample(
                21_000,
                frameHung: true,
                frameResponsive: false,
                activePhase: "write",
                activeDetail: "ReadSQLData",
                phaseElapsedMs: 11_000
            )
        );
        Assert.True(escalated.ShouldLogStall);
        Assert.Equal(HostWatchdogKind.Unresponsive, escalated.Kind);
        Assert.Equal(2, escalated.ReportIndex);
    }

    [Fact]
    public void MarshalStarvedIgnoresFreshEnqueueAfterQuietPeriodAndFiresWhenActuallyStuck()
    {
        var policy = new HostHangWatchdogPolicy();

        // Drain was 20s ago, item was just enqueued at t=1,000ms -> must not fire immediately.
        Assert.False(
            policy.Evaluate(
                Sample(1_000, marshalDepth: 1, marshalLastDrainAgeMs: 20_000, marshalLastEnqueueAgeMs: 50)
            ).ShouldLogStall
        );

        // If the queue drains at t=4,000ms (drain age drops to 200ms), pending clock resets.
        Assert.False(
            policy.Evaluate(
                Sample(4_000, marshalDepth: 1, marshalLastDrainAgeMs: 200, marshalLastEnqueueAgeMs: 50)
            ).ShouldLogStall
        );

        // Now queue stops draining from t=3,800ms onward; by t=9,000ms it has been starved >= 5s.
        Assert.False(
            policy.Evaluate(
                Sample(8_000, marshalDepth: 2, marshalLastDrainAgeMs: 4_200, marshalLastEnqueueAgeMs: 500)
            ).ShouldLogStall
        );
        var starved = policy.Evaluate(
            Sample(9_000, marshalDepth: 2, marshalLastDrainAgeMs: 5_200, marshalLastEnqueueAgeMs: 1_500)
        );
        Assert.True(starved.ShouldLogStall);
        Assert.Equal(HostWatchdogKind.MarshalStarved, starved.Kind);

        var recovered = policy.Evaluate(
            Sample(10_000, marshalDepth: 0, marshalLastDrainAgeMs: 20, marshalLastEnqueueAgeMs: 2_500)
        );
        Assert.True(recovered.ShouldLogRecovery);
        Assert.Equal(HostWatchdogKind.MarshalStarved, recovered.Kind);
    }

    [Fact]
    public void HiddenFrameSuppressesFrameResponsivenessChecks()
    {
        var policy = new HostHangWatchdogPolicy();

        for (long t = 0; t <= 20_000; t += 1_000)
        {
            var d = policy.Evaluate(
                Sample(t, frameVisible: false, frameHung: true, frameResponsive: false, marshalDepth: 3)
            );
            Assert.False(d.ShouldLogStall);
        }
    }

    [Fact]
    public void FormatStallAndRecoveryReportsIncludePhaseLastPhaseAndSanitizedContext()
    {
        var activeSample = Sample(
            15_000,
            frameHung: true,
            frameResponsive: false,
            frameEnabled: true,
            activePhase: "write",
            activeDetail: "ReadSQLData",
            phaseElapsedMs: 5_120,
            heartbeatAgeMs: 5_200,
            marshalDepth: 2,
            marshalLastDrainAgeMs: 5_100,
            marshalLastEnqueueAgeMs: 300,
            debugMode: "design",
            shownModule: "ReadSQLData"
        );
        var activeDecision = new HostWatchdogDecision(true, false, HostWatchdogKind.Unresponsive, 5_120, 1);

        var activeReport = HostHangWatchdogPolicy.FormatStallReport(
            activeDecision,
            activeSample,
            "wndclass_desked_gsk:XLIDE [design]\r\nReadSQLData",
            null
        );

        Assert.Contains("host watchdog: unresponsive for 5120ms (report 1);", activeReport, StringComparison.Ordinal);
        Assert.Contains("phase=write(ReadSQLData) 5120ms", activeReport, StringComparison.Ordinal);
        Assert.Contains(
            "frame(visible=True, hung=True, responsive=False, enabled=True)",
            activeReport,
            StringComparison.Ordinal
        );
        Assert.Contains("dialogs=none", activeReport, StringComparison.Ordinal);
        Assert.DoesNotContain("\r", activeReport, StringComparison.Ordinal);
        Assert.DoesNotContain("\n", activeReport, StringComparison.Ordinal);

        var idleSample = Sample(
            20_000,
            frameHung: true,
            frameResponsive: false,
            activePhase: null,
            lastPhase: "menuExecute",
            lastDetail: null,
            lastPhaseAgeMs: 340
        );
        var idleReport = HostHangWatchdogPolicy.FormatStallReport(
            activeDecision,
            idleSample,
            null,
            "[Microsoft Visual Basic for Applications: Compile error]"
        );

        Assert.Contains("phase=idle (last=menuExecute 340ms ago)", idleReport, StringComparison.Ordinal);
        Assert.Contains(
            "dialogs=[Microsoft Visual Basic for Applications: Compile error]",
            idleReport,
            StringComparison.Ordinal
        );

        var recoveryReport = HostHangWatchdogPolicy.FormatRecoveryReport(
            new HostWatchdogDecision(false, true, HostWatchdogKind.Unresponsive, 6_400, 1),
            idleSample
        );
        Assert.Contains(
            "host watchdog: recovered from unresponsive after 6400ms;",
            recoveryReport,
            StringComparison.Ordinal
        );
    }
}
