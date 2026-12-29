namespace Xlide.Vbe.Shim.Diagnostics;

/// <summary>
/// Lock-free, zero-allocation tracker for whichever XLIDE operation is currently running on the
/// host STA UI thread, plus the last operation that completed.
///
/// Written exclusively on the host UI thread via <see cref="Enter"/> and read from the background
/// <see cref="HostHangWatchdog"/> without taking any locks or touching COM (#580).
/// </summary>
internal static class HostActivity
{
    private static int _hostThreadId;
    private static string? _currentOperation;
    private static string? _currentDetail;
    private static long _currentStartedTick;
    private static string? _lastOperation;
    private static string? _lastDetail;
    private static long _lastEndedTick;

    /// <summary>Records the managed thread ID of the host UI thread so pool threads never clobber state.</summary>
    public static void BindHostThread(int threadId)
    {
        Volatile.Write(ref _hostThreadId, threadId);
        Volatile.Write(ref _currentOperation, null);
        Volatile.Write(ref _currentDetail, null);
        Volatile.Write(ref _currentStartedTick, 0);
        Volatile.Write(ref _lastOperation, null);
        Volatile.Write(ref _lastDetail, null);
        Volatile.Write(ref _lastEndedTick, 0);
    }

    /// <summary>Marks entry into a host-thread operation; dispose the returned scope to restore prior state.</summary>
    public static Scope Enter(string operation, string? detail = null)
    {
        var bound = Volatile.Read(ref _hostThreadId);

        if (bound != 0 && Environment.CurrentManagedThreadId != bound)
        {
            return default;
        }

        var priorOperation = _currentOperation;
        var priorDetail = _currentDetail;
        var priorStarted = _currentStartedTick;

        Volatile.Write(ref _currentDetail, detail);
        Volatile.Write(ref _currentStartedTick, Environment.TickCount64);
        Volatile.Write(ref _currentOperation, operation);

        return new Scope(operation, detail, priorOperation, priorDetail, priorStarted);
    }

    /// <summary>
    /// Reads a best-effort snapshot of the active or most recent host-thread operation from any thread.
    /// </summary>
    public static ActivitySnapshot Snapshot(long nowMs)
    {
        var active = Volatile.Read(ref _currentOperation);

        if (active is not null)
        {
            var detail = Volatile.Read(ref _currentDetail);
            var started = Volatile.Read(ref _currentStartedTick);
            var elapsed = started > 0 ? Math.Max(0, nowMs - started) : 0;
            return new ActivitySnapshot(active, detail, elapsed, null, null, -1);
        }

        var last = Volatile.Read(ref _lastOperation);

        if (last is not null)
        {
            var lastDetail = Volatile.Read(ref _lastDetail);
            var ended = Volatile.Read(ref _lastEndedTick);
            var age = ended > 0 ? Math.Max(0, nowMs - ended) : -1;
            return new ActivitySnapshot(null, null, 0, last, lastDetail, age);
        }

        return new ActivitySnapshot(null, null, 0, null, null, -1);
    }

    internal readonly record struct ActivitySnapshot(
        string? ActivePhase,
        string? ActiveDetail,
        long PhaseElapsedMs,
        string? LastPhase,
        string? LastDetail,
        long LastPhaseAgeMs
    );

    internal readonly struct Scope : IDisposable
    {
        private readonly string? _operation;
        private readonly string? _detail;
        private readonly string? _priorOperation;
        private readonly string? _priorDetail;
        private readonly long _priorStarted;

        public Scope(string operation, string? detail, string? priorOperation, string? priorDetail, long priorStarted)
        {
            _operation = operation;
            _detail = detail;
            _priorOperation = priorOperation;
            _priorDetail = priorDetail;
            _priorStarted = priorStarted;
        }

        public void Dispose()
        {
            if (_operation is null)
            {
                return;
            }

            Volatile.Write(ref _lastDetail, _detail);
            Volatile.Write(ref _lastEndedTick, Environment.TickCount64);
            Volatile.Write(ref _lastOperation, _operation);

            Volatile.Write(ref _currentDetail, _priorDetail);
            Volatile.Write(ref _currentStartedTick, _priorStarted);
            Volatile.Write(ref _currentOperation, _priorOperation);
        }
    }
}
