using System.Text;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Diagnostics;

/// <summary>
/// Background monitor that detects host UI-thread stalls in both Release and Debug builds without
/// touching COM or marshalling onto the UI thread (#580).
///
/// On healthy ticks it performs only lightweight Win32 window state checks and volatile reads.
/// When <see cref="HostHangWatchdogPolicy"/> reports a stall episode, it captures the active or
/// last XLIDE host phase, marshal queue health, foreground window class/title, and standing
/// process dialogs into the shim log so hung sessions never end in silence.
/// </summary>
internal sealed class HostHangWatchdog : IDisposable
{
    private const int PollIntervalMs = 1000;
    private const uint PingTimeoutMs = 500;
    private const int JoinTimeoutMs = 1500;
    private readonly Func<nint> _getFrame;
    private readonly Func<(int Depth, long LastDrainAgeMs, long LastEnqueueAgeMs)> _getMarshalQueue;
    private readonly Func<string?> _getDebugMode;
    private readonly Func<string?> _getShownModule;
    private readonly HostHangWatchdogPolicy _policy = new();
    private readonly ManualResetEventSlim _stop = new(false);
    private readonly Thread _thread;
    private int _disposed;

    private HostHangWatchdog(
        Func<nint> getFrame,
        Func<(int Depth, long LastDrainAgeMs, long LastEnqueueAgeMs)> getMarshalQueue,
        Func<string?> getDebugMode,
        Func<string?> getShownModule
    )
    {
        _getFrame = getFrame;
        _getMarshalQueue = getMarshalQueue;
        _getDebugMode = getDebugMode;
        _getShownModule = getShownModule;

        _thread = new Thread(Run)
        {
            IsBackground = true,
            Name = "XlideHostWatchdog",
            Priority = ThreadPriority.BelowNormal
        };
        _thread.Start();
    }

    public static HostHangWatchdog Start(
        Func<nint> getFrame,
        Func<(int Depth, long LastDrainAgeMs, long LastEnqueueAgeMs)> getMarshalQueue,
        Func<string?> getDebugMode,
        Func<string?> getShownModule
    ) => new(getFrame, getMarshalQueue, getDebugMode, getShownModule);

    private void Run()
    {
        while (!_stop.Wait(PollIntervalMs))
        {
            try
            {
                PollOnce();
            }

            catch (Exception ex)
            {
                Log.Verbose($"host watchdog: poll tick failed ({ex.GetType().Name})");
            }
        }
    }

    private void PollOnce()
    {
        var frame = _getFrame();
        var frameVisible = frame != 0 && Win32.IsWindow(frame) && Win32.IsWindowVisible(frame);
        var frameHung = false;
        var frameEnabled = true;
        var frameResponsive = true;

        if (frameVisible)
        {
            frameHung = Win32.IsHungAppWindow(frame);
            frameEnabled = Win32.IsWindowEnabled(frame);
            frameResponsive = Win32.SendMessageTimeout(frame, 0, 0, 0, Win32.SmtoAbortIfHung, PingTimeoutMs, out _)
                != 0;
        }

        var now = Environment.TickCount64;
        var activity = HostActivity.Snapshot(now);
        var marshal = _getMarshalQueue();

        var sample = new HostWatchdogSample(
            NowMs: now,
            FrameVisible: frameVisible,
            FrameHung: frameHung,
            FrameResponsive: frameResponsive,
            FrameEnabled: frameEnabled,
            ActivePhase: activity.ActivePhase,
            ActiveDetail: activity.ActiveDetail,
            PhaseElapsedMs: activity.PhaseElapsedMs,
            LastPhase: activity.LastPhase,
            LastDetail: activity.LastDetail,
            LastPhaseAgeMs: activity.LastPhaseAgeMs,
            HeartbeatExpected: PerfCounters.PollingExpected,
            HeartbeatAgeMs: PerfCounters.HeartbeatAgeMs,
            MarshalDepth: marshal.Depth,
            MarshalLastDrainAgeMs: marshal.LastDrainAgeMs,
            MarshalLastEnqueueAgeMs: marshal.LastEnqueueAgeMs,
            DebugMode: _getDebugMode(),
            ShownModule: _getShownModule()
        );

        var decision = _policy.Evaluate(sample);

        if (decision.ShouldLogStall)
        {
            var foreground = DescribeForegroundWindow();
            var dialogs = DescribeDialogs();
            Log.Warn(HostHangWatchdogPolicy.FormatStallReport(decision, sample, foreground, dialogs));
        }

        else if (decision.ShouldLogRecovery)
        {
            Log.Info(HostHangWatchdogPolicy.FormatRecoveryReport(decision, sample));
        }
    }

    private static string? DescribeForegroundWindow()
    {
        try
        {
            var fg = Win32.GetForegroundWindow();

            if (fg == 0 || !Win32.IsWindow(fg))
            {
                return null;
            }

            var className = Win32.ReadClassName(fg);
            var title = Win32.ReadWindowTextTimeout(fg, 150);

            if (className.Length == 0 && title.Length == 0)
            {
                return $"0x{fg:X}";
            }

            return title.Length == 0 ? className : $"{className}:{title}";
        }

        catch
        {
            return null;
        }
    }

    private static string? DescribeDialogs()
    {
        try
        {
            var dialogs = DialogWatch.Dialogs();

            if (dialogs.Length == 0)
            {
                return null;
            }

            var sb = new StringBuilder();

            for (var i = 0; i < dialogs.Length && i < 4; i++)
            {
                if (i > 0)
                {
                    sb.Append("; ");
                }

                var d = dialogs[i];
                sb.Append('[');
                sb.Append(d.Caption);

                if (!string.IsNullOrWhiteSpace(d.Text))
                {
                    sb.Append(": ");
                    sb.Append(d.Text);
                }

                sb.Append(']');
            }

            if (dialogs.Length > 4)
            {
                sb.Append($" (+{dialogs.Length - 4} more)");
            }

            return sb.ToString();
        }

        catch
        {
            return null;
        }
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0)
        {
            return;
        }

        try
        {
            _stop.Set();
        }

        catch (ObjectDisposedException) { }

        if (_thread.IsAlive)
        {
            _thread.Join(JoinTimeoutMs);
        }

        if (!_thread.IsAlive)
        {
            _stop.Dispose();
        }
    }
}
