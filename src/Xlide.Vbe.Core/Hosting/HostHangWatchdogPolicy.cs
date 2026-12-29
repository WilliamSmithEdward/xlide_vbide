using System.Globalization;
using System.Text;

namespace Xlide.Vbe.Core.Hosting;

/// <summary>Classification of a detected host UI-thread stall episode.</summary>
public enum HostWatchdogKind
{
    None = 0,
    LongPhase = 1,
    MarshalStarved = 2,
    Unresponsive = 3
}

/// <summary>
/// One lock-free observation of the host UI thread, collected from a background watchdog without
/// touching COM or marshalling onto the UI thread.
/// </summary>
public sealed record HostWatchdogSample(
    long NowMs,
    bool FrameVisible,
    bool FrameHung,
    bool FrameResponsive,
    bool FrameEnabled,
    string? ActivePhase,
    string? ActiveDetail,
    long PhaseElapsedMs,
    string? LastPhase,
    string? LastDetail,
    long LastPhaseAgeMs,
    bool HeartbeatExpected,
    long HeartbeatAgeMs,
    int MarshalDepth,
    long MarshalLastDrainAgeMs,
    long MarshalLastEnqueueAgeMs,
    string? DebugMode,
    string? ShownModule
);

/// <summary>What the watchdog should emit for a given sample.</summary>
public readonly record struct HostWatchdogDecision(
    bool ShouldLogStall,
    bool ShouldLogRecovery,
    HostWatchdogKind Kind,
    long StallDurationMs,
    int ReportIndex
);

/// <summary>
/// Stateful policy for detecting and rate-limiting host UI-thread stall reports in Release and
/// Debug sessions (#580).
///
/// Distinguishes three conditions without false-alarming on ordinary modal dialogs (such as Tools
/// -> References, where the frame is disabled but still actively pumping messages):
/// - <see cref="HostWatchdogKind.Unresponsive"/>: Windows reports <c>IsHungAppWindow</c> or
///   <c>SendMessageTimeout(WM_NULL)</c> fails continuously for at least the unresponsive threshold.
/// - <see cref="HostWatchdogKind.MarshalStarved"/>: queued host-thread actions remain undrained
///   for at least the marshal starvation threshold while the editor frame is visible.
/// - <see cref="HostWatchdogKind.LongPhase"/>: an XLIDE host-thread phase remains active beyond
///   the long-phase threshold even while the message pump stays alive (for example, a huge module
///   write or a synchronous modal nested loop).
/// </summary>
public sealed class HostHangWatchdogPolicy
{
    public const long DefaultUnresponsiveThresholdMs = 5_000;
    public const long DefaultMarshalStarvedThresholdMs = 5_000;
    public const long DefaultLongPhaseThresholdMs = 10_000;
    public const long DefaultRepeatReportIntervalMs = 30_000;
    public const int DefaultMaxReportsPerEpisode = 5;
    private readonly long _unresponsiveThresholdMs;
    private readonly long _marshalStarvedThresholdMs;
    private readonly long _longPhaseThresholdMs;
    private readonly long _repeatReportIntervalMs;
    private readonly int _maxReportsPerEpisode;
    private long? _unresponsiveSinceMs;
    private long? _marshalPendingSinceMs;
    private HostWatchdogKind _episodeKind;
    private long _episodeStartMs;
    private long _lastReportMs;
    private int _reportsEmitted;

    public HostHangWatchdogPolicy(
        long unresponsiveThresholdMs = DefaultUnresponsiveThresholdMs,
        long marshalStarvedThresholdMs = DefaultMarshalStarvedThresholdMs,
        long longPhaseThresholdMs = DefaultLongPhaseThresholdMs,
        long repeatReportIntervalMs = DefaultRepeatReportIntervalMs,
        int maxReportsPerEpisode = DefaultMaxReportsPerEpisode
    )
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(unresponsiveThresholdMs);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(marshalStarvedThresholdMs);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(longPhaseThresholdMs);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(repeatReportIntervalMs);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxReportsPerEpisode);

        _unresponsiveThresholdMs = unresponsiveThresholdMs;
        _marshalStarvedThresholdMs = marshalStarvedThresholdMs;
        _longPhaseThresholdMs = longPhaseThresholdMs;
        _repeatReportIntervalMs = repeatReportIntervalMs;
        _maxReportsPerEpisode = maxReportsPerEpisode;
    }

    public HostWatchdogDecision Evaluate(HostWatchdogSample sample)
    {
        ArgumentNullException.ThrowIfNull(sample);

        var detected = DetectKind(sample, out var detectedStartMs);

        if (detected == HostWatchdogKind.None)
        {
            if (_episodeKind == HostWatchdogKind.None)
            {
                return default;
            }

            var priorKind = _episodeKind;
            var duration = Math.Max(0, sample.NowMs - _episodeStartMs);
            var reports = _reportsEmitted;

            _episodeKind = HostWatchdogKind.None;
            _episodeStartMs = 0;
            _lastReportMs = 0;
            _reportsEmitted = 0;

            return new HostWatchdogDecision(
                ShouldLogStall: false,
                ShouldLogRecovery: true,
                Kind: priorKind,
                StallDurationMs: duration,
                ReportIndex: reports
            );
        }

        if (_episodeKind == HostWatchdogKind.None)
        {
            _episodeKind = detected;
            _episodeStartMs = detectedStartMs;
            _lastReportMs = sample.NowMs;
            _reportsEmitted = 1;

            return new HostWatchdogDecision(
                ShouldLogStall: true,
                ShouldLogRecovery: false,
                Kind: _episodeKind,
                StallDurationMs: Math.Max(0, sample.NowMs - _episodeStartMs),
                ReportIndex: _reportsEmitted
            );
        }

        var escalated = (int)detected > (int)_episodeKind;

        if (escalated)
        {
            _episodeKind = detected;

            if (_reportsEmitted < _maxReportsPerEpisode)
            {
                _reportsEmitted++;
                _lastReportMs = sample.NowMs;
                return new HostWatchdogDecision(
                    ShouldLogStall: true,
                    ShouldLogRecovery: false,
                    Kind: _episodeKind,
                    StallDurationMs: Math.Max(0, sample.NowMs - _episodeStartMs),
                    ReportIndex: _reportsEmitted
                );
            }

            return default;
        }

        if (_reportsEmitted < _maxReportsPerEpisode && sample.NowMs - _lastReportMs >= _repeatReportIntervalMs)
        {
            _reportsEmitted++;
            _lastReportMs = sample.NowMs;
            return new HostWatchdogDecision(
                ShouldLogStall: true,
                ShouldLogRecovery: false,
                Kind: _episodeKind,
                StallDurationMs: Math.Max(0, sample.NowMs - _episodeStartMs),
                ReportIndex: _reportsEmitted
            );
        }

        return default;
    }

    private HostWatchdogKind DetectKind(HostWatchdogSample sample, out long startMs)
    {
        var unresponsive = false;
        var marshalStarved = false;

        if (!sample.FrameVisible)
        {
            _unresponsiveSinceMs = null;
            _marshalPendingSinceMs = null;
        }

        else
        {
            if (sample.FrameHung || !sample.FrameResponsive)
            {
                _unresponsiveSinceMs ??= sample.NowMs;
                unresponsive = sample.FrameHung
                    || sample.NowMs - _unresponsiveSinceMs.Value >= _unresponsiveThresholdMs;
            }

            else
            {
                _unresponsiveSinceMs = null;
            }

            if (sample.MarshalDepth > 0)
            {
                _marshalPendingSinceMs ??= sample.NowMs;

                if (sample.MarshalLastDrainAgeMs >= 0)
                {
                    var lastDrainTick = sample.NowMs - sample.MarshalLastDrainAgeMs;

                    if (lastDrainTick > _marshalPendingSinceMs.Value)
                    {
                        _marshalPendingSinceMs = lastDrainTick;
                    }
                }

                var pendingAge = sample.NowMs - _marshalPendingSinceMs.Value;
                var drainStale = sample.MarshalLastDrainAgeMs < 0
                    || sample.MarshalLastDrainAgeMs >= _marshalStarvedThresholdMs;
                marshalStarved = pendingAge >= _marshalStarvedThresholdMs && drainStale;
            }

            else
            {
                _marshalPendingSinceMs = null;
            }
        }

        var longPhase = !string.IsNullOrEmpty(sample.ActivePhase) && sample.PhaseElapsedMs >= _longPhaseThresholdMs;

        if (unresponsive)
        {
            startMs = _unresponsiveSinceMs ?? sample.NowMs;
            return HostWatchdogKind.Unresponsive;
        }

        if (marshalStarved)
        {
            startMs = _marshalPendingSinceMs ?? sample.NowMs;
            return HostWatchdogKind.MarshalStarved;
        }

        if (longPhase)
        {
            startMs = sample.NowMs - Math.Max(0, sample.PhaseElapsedMs);
            return HostWatchdogKind.LongPhase;
        }

        startMs = 0;
        return HostWatchdogKind.None;
    }

    /// <summary>Formats a single-line diagnostic stall report for the shim log.</summary>
    public static string FormatStallReport(
        HostWatchdogDecision decision,
        HostWatchdogSample sample,
        string? foregroundSummary,
        string? dialogsSummary
    )
    {
        ArgumentNullException.ThrowIfNull(sample);

        var kindLabel = decision.Kind switch
        {
            HostWatchdogKind.Unresponsive => "unresponsive",
            HostWatchdogKind.MarshalStarved => "marshal-starved",
            HostWatchdogKind.LongPhase => "long-phase",
            _ => "stall"
        };

        var sb = new StringBuilder(256);
        sb.Append(
            CultureInfo.InvariantCulture,
            $"host watchdog: {kindLabel} for {decision.StallDurationMs}ms (report {decision.ReportIndex}); "
        );

        AppendPhase(sb, sample);

        sb.Append(
            CultureInfo.InvariantCulture,
            $", frame(visible={sample.FrameVisible}, hung={sample.FrameHung}, responsive={sample.FrameResponsive}, enabled={sample.FrameEnabled})"
        );
        sb.Append(
            CultureInfo.InvariantCulture,
            $", heartbeat={sample.HeartbeatAgeMs}ms(expected={sample.HeartbeatExpected})"
        );
        sb.Append(
            CultureInfo.InvariantCulture,
            $", marshal(depth={sample.MarshalDepth}, drainAge={sample.MarshalLastDrainAgeMs}ms, enqueueAge={sample.MarshalLastEnqueueAgeMs}ms)"
        );

        if (!string.IsNullOrWhiteSpace(sample.DebugMode))
        {
            sb.Append(", mode=");
            sb.Append(CleanToken(sample.DebugMode, 32));
        }

        if (!string.IsNullOrWhiteSpace(sample.ShownModule))
        {
            sb.Append(", module=");
            sb.Append(CleanToken(sample.ShownModule, 80));
        }

        if (!string.IsNullOrWhiteSpace(foregroundSummary))
        {
            sb.Append(", foreground='");
            sb.Append(CleanToken(foregroundSummary, 160));
            sb.Append('\'');
        }

        sb.Append(", dialogs=");
        sb.Append(string.IsNullOrWhiteSpace(dialogsSummary) ? "none" : CleanToken(dialogsSummary, 240));
        return sb.ToString();
    }

    /// <summary>Formats a single-line recovery report once the host thread resumes pumping.</summary>
    public static string FormatRecoveryReport(HostWatchdogDecision decision, HostWatchdogSample sample)
    {
        ArgumentNullException.ThrowIfNull(sample);

        var kindLabel = decision.Kind switch
        {
            HostWatchdogKind.Unresponsive => "unresponsive",
            HostWatchdogKind.MarshalStarved => "marshal-starved",
            HostWatchdogKind.LongPhase => "long-phase",
            _ => "stall"
        };

        var sb = new StringBuilder(128);
        sb.Append(
            CultureInfo.InvariantCulture,
            $"host watchdog: recovered from {kindLabel} after {decision.StallDurationMs}ms; "
        );
        AppendPhase(sb, sample);
        return sb.ToString();
    }

    private static void AppendPhase(StringBuilder sb, HostWatchdogSample sample)
    {
        if (!string.IsNullOrEmpty(sample.ActivePhase))
        {
            sb.Append("phase=");
            sb.Append(CleanToken(sample.ActivePhase, 48));

            if (!string.IsNullOrWhiteSpace(sample.ActiveDetail))
            {
                sb.Append('(');
                sb.Append(CleanToken(sample.ActiveDetail, 64));
                sb.Append(')');
            }

            sb.Append(CultureInfo.InvariantCulture, $" {Math.Max(0, sample.PhaseElapsedMs)}ms");
            return;
        }

        sb.Append("phase=idle");

        if (!string.IsNullOrEmpty(sample.LastPhase))
        {
            sb.Append(" (last=");
            sb.Append(CleanToken(sample.LastPhase, 48));

            if (!string.IsNullOrWhiteSpace(sample.LastDetail))
            {
                sb.Append('(');
                sb.Append(CleanToken(sample.LastDetail, 64));
                sb.Append(')');
            }

            if (sample.LastPhaseAgeMs >= 0)
            {
                sb.Append(CultureInfo.InvariantCulture, $" {sample.LastPhaseAgeMs}ms ago");
            }

            sb.Append(')');
        }
    }

    private static string CleanToken(string value, int maxLength)
    {
        var collapsed = value
            .Replace('\r', ' ')
            .Replace('\n', ' ')
            .Trim();

        if (collapsed.Length <= maxLength)
        {
            return collapsed;
        }

        return collapsed[..(maxLength - 3)] + "...";
    }
}
