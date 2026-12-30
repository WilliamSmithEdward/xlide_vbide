using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// The ghost palettes' own reading thread: the Locals and Watches readers live here, and every
/// accessibility call they make happens here, never on the host thread.
///
/// The day the panels died (2026-08-05, "locals: skipped 4 unreadable element(s)", 24 sessions
/// straight) the crash itself turned out to be an undersized variant out-parameter - see
/// ComVariantBlock in Interop/UiAutomation.cs for that story. The thread stays because the old
/// arrangement was wrong independently: the variable rows are served by the editor's own
/// accessibility provider inside this process, and a client asking from the provider's OWN
/// thread is the configuration the accessibility framework documents as unsupported - it
/// re-enters the provider mid-call and worked on borrowed luck. A separate thread asks the way
/// every real client does: serviced while the editor's thread pumps, which during a break it
/// does constantly - that is what makes the debugger interactive.
///
/// The host thread therefore only ever ASKS (<see cref="RequestRead"/>) and LOOKS
/// (<see cref="Locals"/>, <see cref="Watches"/>); it never waits. If a read wedges, the
/// readings go stale and the log names it, but the editor never hangs. Readings are cleared at
/// break exit so a new break starts empty rather than showing the previous break's variables.
/// </summary>
internal sealed class GhostReaderThread : IDisposable
{
    private readonly nint _localsWindow;
    private readonly nint _watchWindow;
    private readonly Action? _onReadingUpdated;

    /// <summary>Set to ask for a fresh read; set once more to let the loop see the stop flag.</summary>
    private readonly AutoResetEvent _wake = new(initialState: true);
    private Thread? _thread;
    private volatile bool _stopping;
    private volatile bool _disposed;
    private readonly Lock _stateGate = new();
    private long _generation;
    private long _completedReads;
    private long _requestedSeq = 1;
    private long _completedSeq;
    private long _cancelEpoch;
    private long _tailEpoch = 1;
    private int _paused;
    private int _readLocals;
    private int _reading;
    private long _lastRequestAtMs = Environment.TickCount64;
    private long _readStartedAtMs;
    private long _holdWatchReadsUntilMs;
    private LocalsReader.LocalsSnapshot? _locals;
    private IReadOnlyList<WatchReader.WatchRow>? _watches;

    private sealed record ToggleRequest(int Index, string Expression, int Depth, string? Context);

    private sealed record WatchActionRequest(
        int Index,
        string Expression,
        string? Context,
        bool Delete,
        TaskCompletionSource<bool>? Completion
    );

    private ToggleRequest? _pendingToggle;
    private ToggleRequest? _pendingWatchToggle;
    private WatchActionRequest? _pendingWatchAction;

    private GhostReaderThread(nint localsWindow, nint watchWindow, Action? onReadingUpdated)
    {
        _localsWindow = localsWindow;
        _watchWindow = watchWindow;
        _onReadingUpdated = onReadingUpdated;
    }

    /// <summary>The latest Locals reading, or null when none has succeeded since the last clear.</summary>
    public LocalsReader.LocalsSnapshot? Locals => Volatile.Read(ref _locals);

    /// <summary>The latest Watches reading, or null when none has succeeded since the last clear.</summary>
    public IReadOnlyList<WatchReader.WatchRow>? Watches => Volatile.Read(ref _watches);

    /// <summary>Monotonic count of completed read cycles, so callers can wait for a fresh read after a value edit.</summary>
    public long CompletedReads => Interlocked.Read(ref _completedReads);

    /// <summary>
    /// Whether a cross-thread Locals/Watches UIA read is currently queued or running, bounded by
    /// <paramref name="maxWaitMs"/> so a wedged accessibility provider can never stall commands.
    /// </summary>
    public bool IsReadInFlight(int maxWaitMs = 2500)
    {
        if (_stopping || _disposed)
        {
            return false;
        }

        var reading = Volatile.Read(ref _reading) != 0;

        if (!reading)
        {
            if (Volatile.Read(ref _paused) != 0)
            {
                return false;
            }

            if (Interlocked.Read(ref _requestedSeq) == Interlocked.Read(ref _completedSeq))
            {
                return false;
            }
        }

        var referenceMs = reading ? Volatile.Read(ref _readStartedAtMs) : Volatile.Read(ref _lastRequestAtMs);
        return Environment.TickCount64 - referenceMs < maxWaitMs;
    }

    /// <summary>
    /// Marks any cached recovered tail rows dirty so the next read re-walks rows below expanded
    /// nodes (for example after a step, Immediate evaluation, call-stack jump, or value edit).
    /// </summary>
    public void InvalidateTail()
    {
        Volatile.Write(ref _holdWatchReadsUntilMs, 0);
        Interlocked.Increment(ref _tailEpoch);
    }

    /// <summary>Signals any in-flight UIA walk or tail recovery to abort at its next iteration.</summary>
    public void CancelInFlight() => Interlocked.Increment(ref _cancelEpoch);

    /// <summary>
    /// Controls whether <see cref="LocalsReader"/> is polled alongside <see cref="WatchReader"/>.
    /// Locals only exist while paused in Break Mode, whereas configured Watches also live in Design Mode (#636).
    /// </summary>
    public void SetLocalsEnabled(bool enabled) => Volatile.Write(ref _readLocals, enabled ? 1 : 0);

    /// <summary>
    /// Pauses background ghost reads and cancels any in-flight UIA walk so host debugger
    /// transitions (Reset, Step, Continue) or Break-Mode module writes never collide with
    /// cross-thread VBE7 Locals/Watches UIA access (#638).
    /// </summary>
    public void PauseAndCancel()
    {
        Volatile.Write(ref _paused, 1);
        Volatile.Write(ref _holdWatchReadsUntilMs, 0);
        Interlocked.Increment(ref _cancelEpoch);
        Interlocked.Exchange(ref _pendingToggle, null);
        Interlocked.Exchange(ref _pendingWatchToggle, null);
        Interlocked
            .Exchange(ref _pendingWatchAction, null)
            ?.Completion?.TrySetResult(false);
    }

    /// <summary>Allows background ghost reads to run again once Break Mode is stationary.</summary>
    public void Resume()
    {
        if (_stopping || _disposed)
        {
            return;
        }

        Volatile.Write(ref _paused, 0);
    }

    /// <summary>Starts the thread, or returns null when there is no ghost to read.</summary>
    public static GhostReaderThread? Start(nint localsWindow, nint watchWindow, Action? onReadingUpdated = null)
    {
        if (localsWindow == 0 && watchWindow == 0)
        {
            return null;
        }

        var readers = new GhostReaderThread(localsWindow, watchWindow, onReadingUpdated);
        readers._thread = new Thread(readers.Run)
        {
            IsBackground = true,
            Name = "xlide-ghost-reader"
        };
        readers._thread.Start();
        return readers;
    }

    /// <summary>Asks for a fresh read soon. Free to call every poll tick; wakes coalesce.</summary>
    public void RequestRead()
    {
        if (_stopping || _disposed || Volatile.Read(ref _paused) != 0)
        {
            return;
        }

        Volatile.Write(ref _lastRequestAtMs, Environment.TickCount64);
        Interlocked.Increment(ref _requestedSeq);

        try
        {
            _wake.Set();
        }

        catch (ObjectDisposedException)
        {
            // Disposed concurrently during shutdown.
            Interlocked.Exchange(ref _completedSeq, Interlocked.Read(ref _requestedSeq));
        }
    }

    public void ToggleLocal(int index, string expression, int depth, string? context)
    {
        if (_stopping || _disposed || Volatile.Read(ref _paused) != 0)
        {
            return;
        }

        Interlocked.Exchange(ref _pendingToggle, new ToggleRequest(index, expression, depth, context));
        Volatile.Write(ref _lastRequestAtMs, Environment.TickCount64);
        Interlocked.Increment(ref _requestedSeq);

        try
        {
            _wake.Set();
        }

        catch (ObjectDisposedException)
        {
            // Disposed concurrently during shutdown.
            Interlocked.Exchange(ref _completedSeq, Interlocked.Read(ref _requestedSeq));
        }
    }

    public void ToggleWatch(int index, string expression, int depth)
    {
        if (_stopping || _disposed || Volatile.Read(ref _paused) != 0)
        {
            return;
        }

        Interlocked.Exchange(ref _pendingWatchToggle, new ToggleRequest(index, expression, depth, null));
        Volatile.Write(ref _lastRequestAtMs, Environment.TickCount64);
        Interlocked.Increment(ref _requestedSeq);

        try
        {
            _wake.Set();
        }

        catch (ObjectDisposedException)
        {
            // Disposed concurrently during shutdown.
            Interlocked.Exchange(ref _completedSeq, Interlocked.Read(ref _requestedSeq));
        }
    }

    public Task<bool> SelectWatchAsync(int index, string expression, string? context)
    {
        if (_stopping || _disposed || _watchWindow == 0)
        {
            return Task.FromResult(false);
        }

        Volatile.Write(ref _paused, 0);
        var completion = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        Interlocked
            .Exchange(
                ref _pendingWatchAction,
                new WatchActionRequest(index, expression, context, Delete: false, completion)
            )
            ?.Completion?.TrySetResult(false);
        Volatile.Write(ref _lastRequestAtMs, Environment.TickCount64);
        Interlocked.Increment(ref _requestedSeq);

        try
        {
            _wake.Set();
        }

        catch (ObjectDisposedException)
        {
            Interlocked.Exchange(ref _completedSeq, Interlocked.Read(ref _requestedSeq));
            completion.TrySetResult(false);
        }

        return completion.Task;
    }

    public void DeleteWatch(int index, string expression, string? context)
    {
        if (_stopping || _disposed || _watchWindow == 0)
        {
            return;
        }

        Volatile.Write(ref _paused, 0);
        Interlocked
            .Exchange(
                ref _pendingWatchAction,
                new WatchActionRequest(index, expression, context, Delete: true, Completion: null)
            )
            ?.Completion?.TrySetResult(false);
        Interlocked.Increment(ref _tailEpoch);
        Volatile.Write(ref _lastRequestAtMs, Environment.TickCount64);
        Interlocked.Increment(ref _requestedSeq);

        try
        {
            _wake.Set();
        }

        catch (ObjectDisposedException)
        {
            Interlocked.Exchange(ref _completedSeq, Interlocked.Read(ref _requestedSeq));
        }
    }

    /// <summary>
    /// Clears only the Break-Mode Locals reading on break exit so the next break starts clean
    /// without wiping configured Watches in Design Mode (#636).
    /// </summary>
    public void ClearLocalsReadings()
    {
        lock (_stateGate)
        {
            Volatile.Write(ref _readLocals, 0);
            Volatile.Write(ref _holdWatchReadsUntilMs, 0);
            _generation++;
            Interlocked.Increment(ref _cancelEpoch);
            Interlocked.Increment(ref _tailEpoch);
            Volatile.Write(ref _locals, null);
            Interlocked.Exchange(ref _pendingToggle, null);
        }
    }

    /// <summary>
    /// Forgets both readings. Called at break exit: the next break must start with nothing
    /// rather than with the previous break's variables, which are exactly stale enough to
    /// mislead ("stale variables are worse than none").
    /// </summary>
    public void ClearReadings()
    {
        lock (_stateGate)
        {
            Volatile.Write(ref _readLocals, 0);
            Volatile.Write(ref _holdWatchReadsUntilMs, 0);
            _generation++;
            Interlocked.Increment(ref _cancelEpoch);
            Interlocked.Increment(ref _tailEpoch);
            Volatile.Write(ref _locals, null);
            Volatile.Write(ref _watches, null);
            Interlocked.Exchange(ref _pendingToggle, null);
            Interlocked.Exchange(ref _pendingWatchToggle, null);
            Interlocked
                .Exchange(ref _pendingWatchAction, null)
                ?.Completion?.TrySetResult(false);
        }
    }

    private void Run()
    {
        // The automation object, the elements, and every read stay on this one thread, so the
        // apartment can simply be the multithreaded one - the same shape as any external
        // accessibility client.
        var initialized = Win32.CoInitializeEx(0, Win32.ApartmentMultithreaded) >= 0;

        LocalsReader? locals = null;
        WatchReader? watches = null;
        long observedGeneration = -1;

        try
        {
            locals = _localsWindow != 0 ? LocalsReader.Create(_localsWindow) : null;

            if (_localsWindow != 0)
            {
                Log.Info(
                    locals is null
                        ? "locals: the ghost palette could not be read; the panel sits idle"
                        : $"locals: ghost palette {_localsWindow:X} feeding the panel"
                );
            }

            watches = _watchWindow != 0 ? WatchReader.Create(_watchWindow) : null;

            if (_watchWindow != 0)
            {
                Log.Info(
                    watches is null
                        ? "watch: the ghost palette could not be read; the panel sits idle"
                        : $"watch: ghost palette {_watchWindow:X} feeding the panel"
                );
            }

            while (!_stopping)
            {
                _wake.WaitOne();

                if (_stopping)
                {
                    break;
                }

                var targetSeq = Interlocked.Read(ref _requestedSeq);

                if (Volatile.Read(ref _paused) != 0)
                {
                    Interlocked
                        .Exchange(ref _pendingWatchAction, null)
                        ?.Completion?.TrySetResult(false);
                    Interlocked.Exchange(ref _completedSeq, targetSeq);
                    continue;
                }

                if (
                    targetSeq == Interlocked.Read(ref _completedSeq)
                    && Volatile.Read(ref _pendingToggle) is null
                    && Volatile.Read(ref _pendingWatchToggle) is null
                    && Volatile.Read(ref _pendingWatchAction) is null
                )
                {
                    continue;
                }

                var cancelEpoch = Interlocked.Read(ref _cancelEpoch);
                var tailEpoch = Interlocked.Read(ref _tailEpoch);
                bool IsCancelled() =>
                    _stopping || Volatile.Read(ref _paused) != 0 || Interlocked.Read(ref _cancelEpoch) != cancelEpoch;

                Volatile.Write(ref _readStartedAtMs, Environment.TickCount64);
                Volatile.Write(ref _reading, 1);

                try
                {
                    long generation;

                    lock (_stateGate)
                    {
                        generation = _generation;
                    }

                    if (generation != observedGeneration)
                    {
                        observedGeneration = generation;
                        locals?.ClearTailCache();
                        watches?.ClearTailCache();
                    }

                    if (IsCancelled())
                    {
                        continue;
                    }

                    var updatedAny = false;
                    var readLocals = Volatile.Read(ref _readLocals) != 0;

                    if (
                        readLocals
                        && Interlocked.Exchange(ref _pendingToggle, null) is { } toggle
                        && Volatile.Read(ref _locals) is { } previous
                        && string.Equals(
                            previous.Context ?? string.Empty,
                            toggle.Context ?? string.Empty,
                            StringComparison.Ordinal
                        )
                        && toggle.Index >= 0
                        && toggle.Index < previous.Rows.Count
                        && previous.Rows[toggle.Index] is { } row
                        && row.Expression == toggle.Expression
                        && row.Depth == toggle.Depth
                    )
                    {
                        var toggleStarted = Environment.TickCount64;
                        locals?.Toggle(toggle.Index, toggle.Expression, toggle.Depth, IsCancelled);
                        Log.Verbose(
                            $"locals: toggle '{toggle.Expression}' row {toggle.Index} posted in {Environment.TickCount64 - toggleStarted}ms"
                        );
                    }

                    if (IsCancelled())
                    {
                        continue;
                    }

                    var readStarted = Environment.TickCount64;

                    if (
                        readLocals && Volatile.Read(ref _readLocals) != 0 && locals?.Read(tailEpoch, IsCancelled) is {
                        } snapshot
                        && !IsCancelled()
                    )
                    {
                        var elapsed = Environment.TickCount64 - readStarted;

                        if (elapsed > 100) Log.Verbose($"locals: read {snapshot.Rows.Count} row(s) in {elapsed}ms");

                        lock (_stateGate)
                        {
                            if (_generation == generation && Volatile.Read(ref _readLocals) != 0 && !IsCancelled())
                            {
                                Volatile.Write(ref _locals, snapshot);
                                updatedAny = true;
                            }
                        }
                    }

                    if (IsCancelled())
                    {
                        continue;
                    }

                    if (Interlocked.Exchange(ref _pendingWatchAction, null) is { } watchAction)
                    {
                        var ok = !IsCancelled() && watches?.SelectTopLevelRow(
                            watchAction.Index,
                            watchAction.Expression,
                            watchAction.Context,
                            deleteSelected: watchAction.Delete,
                            IsCancelled
                        )
                            == true;

                        if (ok && !watchAction.Delete && !IsCancelled())
                        {
                            // Hold periodic Watch reads briefly so RecoverTail does not step VK_DOWN
                            // off the selected top-level Watch row before EditWatch (940) or
                            // DeleteWatch (1083) executes on the host UI thread (#636).
                            Volatile.Write(ref _holdWatchReadsUntilMs, Environment.TickCount64 + 800);
                        }

                        watchAction.Completion?.TrySetResult(ok && !IsCancelled());

                        if (watchAction.Delete && ok)
                        {
                            tailEpoch = Interlocked.Increment(ref _tailEpoch);
                        }
                    }

                    if (IsCancelled())
                    {
                        continue;
                    }

                    if (
                        Interlocked.Exchange(ref _pendingWatchToggle, null) is { } watchToggle
                        && Volatile.Read(ref _watches) is { } previousWatches
                        && watchToggle.Index >= 0
                        && watchToggle.Index < previousWatches.Count
                        && previousWatches[watchToggle.Index] is { } watchRow
                        && watchRow.Expression == watchToggle.Expression
                        && watchRow.Depth == watchToggle.Depth
                    )
                    {
                        Volatile.Write(ref _holdWatchReadsUntilMs, 0);
                        var toggleStarted = Environment.TickCount64;
                        watches?.Toggle(watchToggle.Index, watchToggle.Expression, watchToggle.Depth, IsCancelled);
                        Log.Verbose(
                            $"watch: toggle '{watchToggle.Expression}' row {watchToggle.Index} posted in {Environment.TickCount64 - toggleStarted}ms"
                        );
                    }

                    if (IsCancelled())
                    {
                        continue;
                    }

                    if (
                        Environment.TickCount64 >= Volatile.Read(ref _holdWatchReadsUntilMs) && watches?.Read(
                            tailEpoch,
                            IsCancelled
                        ) is { } reading
                        && !IsCancelled()
                    )
                    {
                        lock (_stateGate)
                        {
                            if (_generation == generation && !IsCancelled())
                            {
                                Volatile.Write(ref _watches, reading);
                                updatedAny = true;
                            }
                        }
                    }

                    if (updatedAny && !IsCancelled())
                    {
                        _onReadingUpdated?.Invoke();
                    }
                }

                finally
                {
                    Interlocked.Exchange(ref _completedSeq, targetSeq);
                    Volatile.Write(ref _reading, 0);
                    Interlocked.Increment(ref _completedReads);
                }
            }
        }

        catch (Exception ex)
        {
            // Nothing on this thread may escape: an unhandled exception here would take the
            // host process down. The panels go quiet; the log says why.
            Log.Error("ghost reader: the reading thread died", ex);
        }

        finally
        {
            Interlocked
                .Exchange(ref _pendingWatchAction, null)
                ?.Completion?.TrySetResult(false);
            Interlocked.Exchange(ref _completedSeq, Interlocked.Read(ref _requestedSeq));
            Volatile.Write(ref _reading, 0);
            locals?.Dispose();
            watches?.Dispose();

            if (initialized)
            {
                Win32.CoUninitialize();
            }
        }
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _stopping = true;

        try
        {
            _wake.Set();
        }

        catch (ObjectDisposedException)
        {
            // Already disposed.
        }

        // Bounded: the thread may be inside a cross-thread accessibility call that THIS thread
        // has to pump to answer, so waiting forever here would deadlock the host. An abandoned
        // background thread costs nothing worse than a stale log line at process exit.
        var joined = true;

        if (_thread is { } thread && !thread.Join(500))
        {
            joined = false;
            Log.Warn("ghost reader: the reading thread did not stop in time; abandoned");
        }

        _thread = null;
        _disposed = true;

        if (joined)
        {
            _wake.Dispose();
        }

        ClearReadings();
    }
}
