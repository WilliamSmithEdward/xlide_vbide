using System.ComponentModel;
using System.Diagnostics;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Engine;

/// <summary>Outcome of starting the background analysis engine, carrying structured diagnostics on failure (#576).</summary>
internal sealed record EngineStartResult(EngineClient? Client, EngineStartFailure? Failure);

/// <summary>
/// Owns the analysis engine: starts it, talks to it, and makes sure it dies with us.
///
/// The engine runs in its own process so a slow or failing analysis cannot stall the thread the
/// user is typing on. That isolation is only real if the process is genuinely disposable, so
/// nothing here waits on it from the host user interface thread and every call has a deadline.
///
/// A missing or broken engine is not an error the user should see. The add-in works without
/// analysis; it simply has less to say.
/// </summary>
internal sealed class EngineClient : IAsyncDisposable
{
    private readonly string _executablePath;
    private readonly string _pipeName;
    private Process? _process;
    private NamedPipeClientStream? _pipe;
    private StreamWriter? _writer;
    private StreamReader? _reader;
    private KillOnCloseJob? _job;
    private int _nextId = 1;

    /// <summary>
    /// One request on the pipe at a time. The protocol pairs each answer with the last question
    /// by position, so two concurrent calls would take each other's answers.
    ///
    /// The gate takes them in arrival order with ONE exception, which is its whole reason for
    /// being: a query the developer is waiting for may go in front of background work that is
    /// only queued, never in front of anything that changes what the engine holds. See CallGate
    /// for the measurements that put it there.
    /// </summary>
    private readonly CallGate _oneCall = new();

    /// <summary>
    /// A SECOND ENGINE PROCESS, for the questions a person is waiting on (#219).
    ///
    /// An engine answers one request at a time, and a diagnostics pass over a large module is
    /// seconds of it: 2.4 s for 255,000 characters, 15 s for a module at VBA's ceiling. The gate
    /// above lets a hover go in front of a pass that is QUEUED. It cannot stop the one that is
    /// running, so a hover asked for during a pass waited for all of it, and the page's own two
    /// seconds ran out first: the tooltip showed nothing. Measured 2026-12-04: hover waited up to
    /// 2,351 ms for an answer that costs 15.
    ///
    /// So the questions that only READ what the engine holds, and that somebody is waiting for,
    /// go to a process of their own. Both processes are told the same things in the same order -
    /// every seed, every close, every edit - so they hold the same projects and the same text,
    /// and the second never has a pass in front of it. See <see cref="AnswersOnTheQuickLane"/>
    /// and <see cref="ChangesWhatBothLanesHold"/>.
    ///
    /// Null on the second process itself, when it could not be started, and once it has been
    /// retired. Without it every call goes down the one lane, as it always did.
    /// </summary>
    private EngineClient? _quick;

    /// <summary>True on the second process. It names itself in the log and in the counters.</summary>
    private readonly bool _isQuickLane;

    /// <summary>
    /// Held while a change takes its place in BOTH lanes' queues. A change's place in the queue
    /// is its meaning, and two changes made on two threads must not land in one order here and
    /// the other order there, or the lanes hold different text from then on.
    /// </summary>
    private readonly object _sameOrder = new();
    private volatile bool _disposed;
    private volatile bool _shuttingDown;
    private volatile bool _broken;
    private int _exitNotified;
    private EventHandler? _runtimeExitedHandler;
    private volatile string? _runtimeFailureDetail;
    private readonly List<string> _stderrCapture = [];
    private readonly List<string> _stdoutCapture = [];
    private readonly object _outputCaptureLock = new();

    /// <summary>
    /// Raised once (off the host thread) when the main engine process exits or breaks unexpectedly
    /// after connecting, so <see cref="AnalysisService"/> can recover even while the editor is idle (#576).
    /// </summary>
    public Action<string?>? UnexpectedExit { get; set; }

    /// <summary>Most recent runtime disconnect or exit detail if this engine stopped after connecting (#576).</summary>
    public string? LastFailureDetail => _runtimeFailureDetail ?? BuildRuntimeExitDetail();

    private void NotifyUnexpectedExit(string? detail)
    {
        if (_isQuickLane || _disposed || _shuttingDown)
        {
            return;
        }

        if (UnexpectedExit is not { } handler)
        {
            return;
        }

        if (Interlocked.Exchange(ref _exitNotified, 1) != 0)
        {
            return;
        }

        _ = Task.Run(() =>
        {
            try
            {
                handler(detail);
            }

            catch (Exception ex)
            {
                Log.Verbose($"engine: unexpected-exit notification failed ({ex.GetType().Name})");
            }
        });
    }

    private string? BuildRuntimeExitDetail()
    {
        var process = _process;

        if (process is null)
        {
            return null;
        }

        try
        {
            if (process.HasExited)
            {
                return EngineStartFailure.ExitedUnexpectedly(process.ExitCode, SnapshotOutputSnippet()).Detail;
            }
        }

        catch (Exception)
        {
            // Process handle already disposed.
        }

        return null;
    }

    private string? SnapshotOutputSnippet()
    {
        lock (_outputCaptureLock)
        {
            return EngineLaunchPolicy.ExtractStderrSnippet(_stderrCapture)
                ?? EngineLaunchPolicy.ExtractStderrSnippet(_stdoutCapture);
        }
    }

    private EngineClient(string executablePath, bool isQuickLane = false)
    {
        _executablePath = executablePath;
        _isQuickLane = isQuickLane;

        // Unique per add-in instance: two hosts open at once must not share a pipe.
        _pipeName = $"xlide-{Environment.ProcessId}-{Guid.NewGuid():N}";
    }

    public bool IsRunning
    {
        get
        {
            if (_disposed || _broken)
            {
                return false;
            }

            var process = _process;
            var pipe = _pipe;

            if (process is null || pipe is null)
            {
                return false;
            }

            try
            {
                return !process.HasExited && pipe.IsConnected;
            }

            catch (Exception ex) when (ex is InvalidOperationException or ObjectDisposedException)
            {
                return false;
            }
        }
    }

    private sealed class EngineStartException(EngineStartFailure failure, Exception? inner = null) : Exception(
        failure.Detail,
        inner
    )
    {
        public EngineStartFailure Failure { get; } = failure;
    }

    /// <summary>
    /// Starts the engine and connects to it, or returns null when it cannot be started. A null
    /// result is an ordinary outcome and is logged, not thrown.
    /// </summary>
    public static async Task<EngineClient?> StartAsync(string executablePath, CancellationToken cancellation)
    {
        var result = await StartWithDiagnosticsAsync(executablePath, cancellation).ConfigureAwait(false);
        return result.Client;
    }

    /// <summary>
    /// Starts the engine and returns either the connected client or a structured failure summary
    /// explaining why the launch or pipe handshake failed (#576).
    /// </summary>
    public static async Task<EngineStartResult> StartWithDiagnosticsAsync(
        string executablePath,
        CancellationToken cancellation
    )
    {
        if (!File.Exists(executablePath))
        {
            var missing = EngineStartFailure.MissingExecutable(executablePath);
            var parent = Path.GetDirectoryName(executablePath);
            var parentExists = parent is { Length: > 0 } && Directory.Exists(parent);
            Log.Warn(
                $"engine: {missing.Detail} (dirExists={parentExists}, shimDir={ShimModule.Directory ?? "null"}, sharedDir={ShimModule.SharedDirectory ?? "null"}), continuing without analysis"
            );
            return new EngineStartResult(null, missing);
        }

        var client = new EngineClient(executablePath);

        // Start the main lane first so antivirus scanners and the OS page cache warm the 90 MB
        // executable once rather than contending across two simultaneous cold spawns (#567).
        // The quick lane still launches immediately after and before the first project/open so
        // both lanes receive every seed and edit in lockstep.
        try
        {
            await client
                .LaunchAsync(cancellation)
                .ConfigureAwait(false);
            Log.Info($"engine: connected on {client._pipeName}");
        }

        catch (EngineStartException ex)
        {
            Log.Error($"engine: could not be started ({ex.Failure.Detail})", ex.InnerException ?? ex);
            await client
                .DisposeAsync()
                .ConfigureAwait(false);
            return new EngineStartResult(null, ex.Failure);
        }

        catch (OperationCanceledException) when (cancellation.IsCancellationRequested)
        {
            await client
                .DisposeAsync()
                .ConfigureAwait(false);
            return new EngineStartResult(null, null);
        }

        catch (Exception ex)
        {
            var failure = EngineStartFailure.FromException(ex);
            Log.Error($"engine: could not be started ({failure.Detail})", ex);
            await client
                .DisposeAsync()
                .ConfigureAwait(false);
            return new EngineStartResult(null, failure);
        }

        var quick = new EngineClient(executablePath, isQuickLane: true);

        if (
            await quick
                .TryLaunchAsync(cancellation)
                .ConfigureAwait(false)
        )
        {
            client._quick = quick;
        }

        else
        {
            await quick
                .DisposeAsync()
                .ConfigureAwait(false);
        }

        return new EngineStartResult(client, null);
    }

    /// <summary>
    /// Starts the second process. Its failure is not the engine's: the first one answers
    /// everything on its own, as it did before there were two.
    /// </summary>
    private async Task<bool> TryLaunchAsync(CancellationToken cancellation)
    {
        try
        {
            await LaunchAsync(cancellation).ConfigureAwait(false);
            Log.Info($"engine: quick lane connected on {_pipeName}");
            return true;
        }

        catch (Exception ex)
        {
            Log.Warn(
                $"engine: the quick lane could not be started ({ex.GetType().Name}: {ex.Message}); "
                    + "hover and completions will wait their turn behind analysis"
            );
            return false;
        }
    }

    /// <summary>True while the second process is answering the interactive questions.</summary>
    public bool QuickLaneIsUp => _quick is { IsRunning: true };

    private async Task LaunchAsync(CancellationToken cancellation)
    {
        var startInfo = new ProcessStartInfo(_executablePath)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };

        if (EngineLaunchPolicy.ResolveWorkingDirectory(_executablePath) is { } workingDir)
        {
            startInfo.WorkingDirectory = workingDir;
        }

        if (!_isQuickLane)
        {
            try
            {
                var info = new FileInfo(_executablePath);
                Log.Info(
                    $"engine: launching {_executablePath} ({info.Length:N0} bytes, {info.LastWriteTimeUtc:yyyy-MM-ddTHH:mm:ssZ}, cwd {startInfo.WorkingDirectory ?? "(inherited)"})"
                );
            }

            catch (Exception)
            {
                // Best-effort diagnostic metadata only.
            }
        }

        // Prevent inherited machine/host Node flags (for example NODE_OPTIONS) from breaking the
        // embedded Node single-executable engine (#576).
        var strippedVars = EngineLaunchPolicy.SanitizeEnvironment(startInfo.Environment);

        if (strippedVars > 0 && !_isQuickLane)
        {
            Log.Info($"engine: stripped {strippedVars} inherited Node environment variable(s) before launch");
        }

        startInfo.ArgumentList.Add("--pipe");
        startInfo.ArgumentList.Add(_pipeName);

        for (var launchAttempt = 0; ; launchAttempt++)
        {
            try
            {
                _process = Process.Start(startInfo)
                    ?? throw new InvalidOperationException("The engine process handle was null.");
                break;
            }

            catch (Win32Exception ex) when (
                launchAttempt == 0
                && EngineLaunchPolicy.IsTransientLaunchWin32Error(ex.NativeErrorCode)
                && !cancellation.IsCancellationRequested
            )
            {
                Log.Warn(
                    $"engine: transient file lock starting {_executablePath} (Win32 error {ex.NativeErrorCode}); retrying in 1.5s"
                );
                await Task
                    .Delay(1500, cancellation)
                    .ConfigureAwait(false);
            }

            catch (Exception ex)
            {
                throw new EngineStartException(EngineStartFailure.FromLaunchException(ex, _executablePath), ex);
            }
        }

        // Tie the engine to this process at the operating system level. If the host is terminated
        // rather than closed, and nothing here gets to run, the engine still goes with it: a
        // background process outliving its only client is a process nobody will ever clean up.
        try
        {
            _job = KillOnCloseJob.Create();

            if (_job is not null && !_job.Assign(_process))
            {
                Log.Verbose(
                    $"engine: could not assign child process to kill-on-close job (Win32 error {Marshal.GetLastWin32Error()})"
                );
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"engine: kill-on-close job assignment skipped ({ex.GetType().Name})");
        }

        var stderrDrain = DrainAsync(_process.StandardError, "engine stderr", _stderrCapture, _outputCaptureLock);
        _ = DrainAsync(_process.StandardOutput, "engine", _stdoutCapture, _outputCaptureLock, skipPrefix: "listening ");

        async Task<string?> CaptureOutputOnExitAsync()
        {
            try
            {
                await stderrDrain
                    .WaitAsync(TimeSpan.FromMilliseconds(250), cancellation)
                    .ConfigureAwait(false);
            }

            catch (Exception)
            {
                // Bounded wait only; use whatever lines have already arrived.
            }

            return SnapshotOutputSnippet();
        }

        int? TryReadExitCode()
        {
            try
            {
                return _process.HasExited ? _process.ExitCode : null;
            }

            catch (Exception)
            {
                return null;
            }
        }

        _pipe = new NamedPipeClientStream(".", _pipeName, PipeDirection.InOut, PipeOptions.Asynchronous);

        // Give the main lane room for a cold antivirus scan (45s) while failing immediately if
        // the child process exits early instead of waiting out the full timeout (#567).
        var connectWindow = _isQuickLane ? TimeSpan.FromSeconds(15) : TimeSpan.FromSeconds(45);
        using var connectTimeout = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
        connectTimeout.CancelAfter(connectWindow);

        var processExitedEarly = false;

        void OnProcessExited(object? sender, EventArgs args)
        {
            processExitedEarly = true;

            try
            {
                connectTimeout.Cancel();
            }

            catch (ObjectDisposedException) { }
        }

        try
        {
            _process.EnableRaisingEvents = true;
            _process.Exited += OnProcessExited;

            if (_process.HasExited)
            {
                processExitedEarly = true;
                var stderr = await CaptureOutputOnExitAsync().ConfigureAwait(false);
                throw new EngineStartException(EngineStartFailure.ExitedEarly(TryReadExitCode(), stderr));
            }

            await _pipe
                .ConnectAsync(connectTimeout.Token)
                .ConfigureAwait(false);
        }

        catch (EngineStartException)
        {
            throw;
        }

        catch (OperationCanceledException) when (processExitedEarly && !cancellation.IsCancellationRequested)
        {
            var stderr = await CaptureOutputOnExitAsync().ConfigureAwait(false);
            throw new EngineStartException(EngineStartFailure.ExitedEarly(TryReadExitCode(), stderr));
        }

        catch (OperationCanceledException) when (!cancellation.IsCancellationRequested)
        {
            throw new EngineStartException(EngineStartFailure.PipeTimeout(connectWindow, SnapshotOutputSnippet()));
        }

        finally
        {
            try
            {
                _process.Exited -= OnProcessExited;
            }

            catch (Exception) { }
        }

        _writer = new StreamWriter(_pipe, new UTF8Encoding(false)) { AutoFlush = true };
        _reader = new StreamReader(_pipe, new UTF8Encoding(false));

        // THE HANDSHAKE IS READ, not merely performed.
        //
        // The engine answers `{engine, protocol}` and this discarded it, which made the exchange a
        // liveness check and nothing more. The two sides are built from separate trees - the
        // analyzer comes out of the neighbouring checkout - and the failure mode of a mismatch is
        // not a crash but a method answered wrongly or refused as unknown, hours later, with
        // nothing pointing here. A number that costs one comparison is worth reading.
        //
        // Logged rather than fatal. The shim is the newer half in practice and refusing to start
        // would turn a warning into a dead editor; the line is what turns "hover stopped working"
        // into one grep. Bump ExpectedEngineProtocol on the shim side and `protocol` in
        // engine/src/dispatcher.ts together whenever a method or a shape changes.
        //
        // The second process is told which it is, so it can leave out the part of a seed that
        // none of its answers read. An engine older than that ignores the word and seeds in full.
        var greetingParameters = new Dictionary<string, object>();

        if (_isQuickLane)
        {
            greetingParameters["lane"] = "quick";
        }

        JsonElement? hello;

        try
        {
            hello = await CallAsync("initialize", greetingParameters, cancellation).ConfigureAwait(false);
        }

        catch (Exception ex) when (!cancellation.IsCancellationRequested)
        {
            if (TryReadExitCode() is { } exitCode)
            {
                var stderr = await CaptureOutputOnExitAsync().ConfigureAwait(false);
                throw new EngineStartException(EngineStartFailure.ExitedEarly(exitCode, stderr), ex);
            }

            throw new EngineStartException(EngineStartFailure.HandshakeFailed(ex), ex);
        }

        var spoken = hello is { } greeting
            && greeting.TryGetProperty("protocol", out var protocol)
            && protocol.TryGetInt32(out var version)
            ? version
            : -1;

        if (spoken != ExpectedEngineProtocol)
        {
            Log.Warn(
                $"engine: speaks protocol {(spoken < 0 ? "(none reported)" : spoken.ToString())}"
                    + $" and this build expects {ExpectedEngineProtocol}. The executable at"
                    + $" {_executablePath} may be older than the shim; repackage it with"
                    + " `npm run package --prefix engine`."
            );
        }

        // Watch the main lane after connecting so an idle crash or external kill flips IsRunning
        // and notifies AnalysisService immediately instead of leaving the surface believing analysis
        // is still ready (#576).
        if (!_isQuickLane && _process is { } liveProcess)
        {
            EventHandler onRuntimeExited = (_, _) =>
            {
                if (_disposed || _shuttingDown)
                {
                    return;
                }

                _broken = true;
                var detail = BuildRuntimeExitDetail();

                if (detail is { Length: > 0 })
                {
                    _runtimeFailureDetail ??= detail;
                }

                NotifyUnexpectedExit(_runtimeFailureDetail ?? detail);
            };
            _runtimeExitedHandler = onRuntimeExited;

            try
            {
                liveProcess.EnableRaisingEvents = true;
                liveProcess.Exited += onRuntimeExited;

                if (liveProcess.HasExited && !_disposed && !_shuttingDown)
                {
                    onRuntimeExited(liveProcess, EventArgs.Empty);
                }
            }

            catch (Exception ex) when (ex is InvalidOperationException or ObjectDisposedException)
            {
                // Process already gone before the watcher attached.
            }
        }
    }

    /// <summary>
    /// The engine protocol this build of the shim is written against, answered by `initialize`.
    /// Raise it here and in engine/src/dispatcher.ts together when a method or a shape changes.
    /// </summary>
    private const int ExpectedEngineProtocol = 1;

    /// <summary>
    /// How long an answer may take before the log says so. Above the honest cost of the slowest
    /// legitimate call - a first analysis of a module at VBA's 65,534-line ceiling is about a
    /// second - and far below the pipe's own thirty-second deadline, so it catches a call that
    /// has gone wrong without narrating the ones that are merely large.
    /// </summary>
    private const int SlowAnswerMs = 5000;

    /// <summary>Reads a child stream to the log so it cannot fill its buffer and block the child.</summary>
    private static Task DrainAsync(
        StreamReader stream,
        string label,
        List<string>? capture = null,
        object? captureLock = null,
        string? skipPrefix = null
    ) =>
        Task.Run(
            async () =>
            {
                try
                {
                    while (
                        await stream
                            .ReadLineAsync()
                            .ConfigureAwait(false) is { } line
                    )
                    {
                        if (line.Length > 0)
                        {
                            if (
                                capture is not null
                                && captureLock is not null
                                && (skipPrefix is null || !line.StartsWith(skipPrefix, StringComparison.Ordinal))
                            )
                            {
                                lock (captureLock)
                                {
                                    if (capture.Count < 8)
                                    {
                                        capture.Add(line);
                                    }
                                }
                            }

                            Log.Info($"{label}: {line}");
                        }
                    }
                }

                catch (Exception ex) when (ex is IOException or ObjectDisposedException)
                {
                    // The child exited or the stream was disposed. Nothing to report.
                }
            }
        );

    /// <summary>Replaces everything the engine knows about a project.</summary>
    public async Task<EngineProjectOpened?> OpenProjectAsync(
        string projectId,
        int generation,
        EngineModule[] modules,
        string? conditionalConstants,
        string[]? referenceGuids,
        EngineReferenceLibrary[]? referenceLibraries,
        string[]? referenceNames,
        string? projectName,
        EngineReferenceProject[]? referenceProjects,
        string? designsPath,
        CancellationToken cancellation
    )
    {
        var payload = new Dictionary<string, object>
        {
            ["projectId"] = projectId,
            ["generation"] = generation,
            ["modules"] = modules,
            // WHICH OFFICE APPLICATION, so the engine stops asserting Excel in the ones that are
            // not it. Sent with the project rather than at startup because the engine is a child
            // process that may outlive a project and be re-seeded; the host cannot change under
            // it, but the seeding is the one message guaranteed to carry the fact.
            [
                "host"
            ] = HostApp.Name
        };

        // The project's own `#If` constants, when the saved package had any. Without them every
        // `#If MY_FLAG` is undecidable and both arms are analyzed, so a finding can be reported
        // from an arm the compiler never sees (xlide_vscode#63).
        if (conditionalConstants is { Length: > 0 })
        {
            payload["conditionalConstants"] = conditionalConstants;
        }

        // THE TYPE LIBRARIES THIS PROJECT REFERENCES, as the GUIDs the references declare.
        //
        // A project that references another application's library can name its types: an Excel
        // workbook with a reference to Word compiles `Dim wd As Word.Application`, and its
        // members are checked against Word's model. Without this the analyzer knows only the
        // host, so from 10.0.0 it reports `missing-library-reference` - a compile error - on
        // code that compiles perfectly (measured 2026-09-21 before this was sent).
        //
        // GUIDs rather than names, because the GUID is the library's identity and the name is
        // just what it calls itself. The engine maps known Office libraries through the
        // analyzer's table and uses the snapshots below for other referenced libraries.
        if (referenceGuids is { Length: > 0 })
        {
            payload["referenceGuids"] = referenceGuids;
        }

        if (referenceLibraries is { Length: > 0 })
        {
            payload["referenceLibraries"] = referenceLibraries;
        }

        // AND THEIR NAMES, with the project's own, which is what the analyzer judges a qualified
        // type by: `Dim c As ADODB.Connection` without ActiveX Data Objects is "User-defined type
        // not defined" (xlide_vscode#1477), and no GUID table can say so, because ADO is not a
        // library the analyzer models. Sent only when every reference was read: a list missing
        // one would report that library's types as undefined in code that compiles, and absent
        // keeps the rule silent, as an unknown must.
        if (referenceNames is not null && projectName is { Length: > 0 })
        {
            payload["referenceNames"] = referenceNames;
            payload["projectName"] = projectName;

            // WHICH OF THEM ARE OTHER VBA PROJECTS (#207). A workbook that references an .xlam
            // compiles `LibTwice(2)` against a Public function in it, and no type library says
            // so. The engine holds that project's modules when it is open here, so it is told
            // which one the reference means and reads what it offers from its seed.
            if (referenceProjects is { Length: > 0 })
            {
                payload["referenceProjects"] = referenceProjects;
            }
        }

        // THE DATABASE, in Access, where a form is an object in it rather than a component of the
        // project. The engine reads each form's class and controls from this file, which is the
        // only place they are written down (#240). Sent by no other host.
        if (designsPath is { Length: > 0 })
        {
            payload["filePath"] = designsPath;
        }

        var result = await CallAsync("project/open", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineProjectOpened);
    }

    /// <summary>
    /// What the engine is HOLDING for a module, which nothing could see until now.
    ///
    /// Every finding is computed against that copy, and it is maintained incrementally by
    /// didChange rather than re-sent whole. So a squiggle on the wrong line is always the same
    /// question - does the engine's copy match the surface's? - and there was no way to ask it.
    /// </summary>
    public async Task<JsonElement?> LiveSourceAsync(
        string projectId,
        string moduleName,
        bool includeText,
        CancellationToken cancellation
    )
    {
        var payload = new Dictionary<string, object>
        {
            ["projectId"] = projectId,
            ["moduleName"] = moduleName,
            ["includeText"] = includeText
        };

        return await CallAsync("debug/liveSource", payload, cancellation).ConfigureAwait(false);
    }

    /// <summary>
    /// The same question put to the quick lane, or null when there is none. The two answers are
    /// the same text or the lanes have come apart, which is what a harness asks this to find out.
    /// </summary>
    public async Task<JsonElement?> QuickLaneLiveSourceAsync(
        string projectId,
        string moduleName,
        bool includeText,
        CancellationToken cancellation
    )
    {
        if (_quick is not { IsRunning: true } quick)
        {
            return null;
        }

        var payload = new Dictionary<string, object>
        {
            ["projectId"] = projectId,
            ["moduleName"] = moduleName,
            ["includeText"] = includeText
        };

        return await quick
            .SendAsync("debug/liveSource", payload, cancellation)
            .ConfigureAwait(false);
    }

    /// <summary>
    /// What the language service knows about the host's object model: the type inventory bare,
    /// or one type's members when a name is given. Product knowledge, not project state - the
    /// engine answers before any project opens, and for a host with no model it says so.
    /// </summary>
    public async Task<JsonElement?> KnowledgeModelAsync(string? type, CancellationToken cancellation)
    {
        var payload = new Dictionary<string, object>();

        if (!string.IsNullOrEmpty(type))
        {
            payload["type"] = type;
        }

        return await CallAsync("knowledge/objectModel", payload, cancellation).ConfigureAwait(false);
    }

    /// <summary>The analyzer's rule catalogue: every diagnostic it can raise, classified.</summary>
    public async Task<JsonElement?> KnowledgeAnalyzerAsync(CancellationToken cancellation) =>
        await CallAsync("knowledge/analyzer", [], cancellation).ConfigureAwait(false);

    /// <summary>Switches the active locale across both engine lanes (`workspace/setLocale`).</summary>
    public async Task SetLocaleAsync(string locale, CancellationToken cancellation)
    {
        var payload = new Dictionary<string, object>
        {
            ["locale"] = string.IsNullOrWhiteSpace(locale) ? "en" : locale.Trim()
        };
        _ = await CallAsync("workspace/setLocale", payload, cancellation).ConfigureAwait(false);
    }

    /// <summary>Runs upstream xlide_vscode Power Query M static analysis in the bundled engine.</summary>
    public async Task<JsonElement?> PowerQueryAnalyzeAsync(string? formula, CancellationToken cancellation)
    {
        var payload = new Dictionary<string, object>();

        if (!string.IsNullOrEmpty(formula))
        {
            payload["formula"] = formula;
        }

        return await CallAsync("powerQuery/analyze", payload, cancellation).ConfigureAwait(false);
    }

    /// <summary>Runs upstream xlide_vscode Power Query M static analysis using a pre-serialized JSON params object (formula, queries, and/or graph).</summary>
    public async Task<JsonElement?> PowerQueryAnalyzeRawJsonAsync(string paramsJson, CancellationToken cancellation)
    {
        // Compact and validate JSON object so embedded newlines or non-object roots cannot break newline-framed
        // JSON-RPC transport.
        using var parsed = JsonDocument.Parse(paramsJson);

        if (parsed.RootElement.ValueKind != JsonValueKind.Object)
        {
            throw new ArgumentException("Power Query analyze params must be a JSON object.", nameof(paramsJson));
        }

        var compact = JsonSerializer.Serialize(parsed.RootElement, EngineJsonContext.Default.JsonElement);
        var shared = new Lazy<Task<string>>(() => Task.FromResult(compact));

        if (QuickLane() is { } quick)
        {
            return await quick
                .SendAsync("powerQuery/analyze", [], cancellation, sharedParams: shared)
                .ConfigureAwait(false);
        }

        return await SendAsync("powerQuery/analyze", [], cancellation, sharedParams: shared).ConfigureAwait(false);
    }

    /// <summary>
    /// Asks the engine what an import or export would do.
    ///
    /// The engine answers with the COMPANION EDITOR'S OWN planner, which is why the modules go
    /// with the request: their code would otherwise open the .xlsm to read them, and this workbook
    /// is open in Excel, where the file on disk is stale by definition.
    ///
    /// Generously timed. It reads every file in the folder and compares each against a module, and
    /// a large project against a cold folder is slower than anything else asked of the engine.
    /// </summary>
    public async Task<JsonElement?> SyncPlanAsync(
        string direction,
        string workbookPath,
        string folder,
        string? mode,
        IReadOnlyList<Dictionary<string, object>> modules,
        CancellationToken cancellation,
        string? folderLayout = null
    )
    {
        var payload = new Dictionary<string, object>
        {
            ["direction"] = direction,
            ["workbookPath"] = workbookPath,
            ["folder"] = folder,
            ["modules"] = modules
        };

        if (mode is { Length: > 0 })
        {
            payload["mode"] = mode;
        }

        if (folderLayout is { Length: > 0 })
        {
            payload["folderLayout"] = folderLayout;
        }

        return await CallAsync("sync/plan", payload, cancellation).ConfigureAwait(false);
    }

    /// <summary>Tells the engine a project is gone, so its modules stop answering for it.</summary>
    public async Task CloseProjectAsync(string projectId, CancellationToken cancellation)
    {
        var payload = new Dictionary<string, object> { ["projectId"] = projectId };

        _ = await CallAsync("project/close", payload, cancellation).ConfigureAwait(false);
    }

    /// <summary>
    /// The analyzer's rule catalog, with each rule's legal severity moves. The truth for the
    /// rules modal and the api both: enumerated from the analyzer actually bundled, so what is
    /// offered is exactly what this build can enforce.
    /// </summary>
    public async Task<EngineAnalysisRules?> RulesAsync(CancellationToken cancellation)
    {
        var result = await CallAsync("analysis/rules", [], cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineAnalysisRules);
    }

    /// <summary>Analyses one module and returns its findings.</summary>
    public async Task<EngineDiagnostics?> DiagnoseAsync(
        string projectId,
        int generation,
        string moduleName,
        string moduleType,
        string? source,
        CancellationToken cancellation,
        int? activeIncompleteExpressionOffset = null,
        IReadOnlyDictionary<string, string>? severityOverrides = null
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);
        payload["documentKey"] = $"{projectId}/{moduleName}";
        payload["generation"] = generation;

        if (activeIncompleteExpressionOffset is { } activeOffset)
        {
            payload["activeIncompleteExpressionOffset"] = activeOffset;
        }

        // The developer's machine-wide rule choices. Omitted when empty rather than sent as an
        // empty object, the same manners as `source`: the engine keys its memo on the request's
        // shape, and two spellings of "no overrides" would be two cache entries for one answer.
        if (severityOverrides is { Count: > 0 })
        {
            payload["severityOverrides"] = severityOverrides;
        }

        var result = await CallAsync("textDocument/diagnostics", payload, cancellation).ConfigureAwait(false);

        if (result is null)
        {
            return null;
        }

        return result.Value.Deserialize(EngineJsonContext.Default.EngineDiagnostics);
    }

    /// <summary>
    /// The payload every module-scoped call starts from: which project, which module, what kind of
    /// module it is, and the live source when the caller has one.
    ///
    /// Written once because it was written twelve times. The rule that matters is the last one -
    /// source is OMITTED rather than sent as null, because the engine reads a missing source as
    /// "use the seeded copy" - and a rule spelled out twelve times is a rule that will one day be
    /// spelled eleven ways.
    /// </summary>
    private static Dictionary<string, object> ModulePayload(
        string projectId,
        string moduleName,
        string moduleType,
        string? source
    )
    {
        var payload = new Dictionary<string, object>
        {
            ["projectId"] = projectId,
            ["moduleName"] = moduleName,
            ["moduleType"] = moduleType
        };

        if (source is not null)
        {
            payload["source"] = source;
        }

        return payload;
    }

    /// <summary>Asks what can be typed at an offset into a module's live source.</summary>
    public async Task<EngineCompletions?> CompleteAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        int offset,
        CancellationToken cancellation,
        string? triggerCharacter = null
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);
        payload["offset"] = offset;

        if (!string.IsNullOrEmpty(triggerCharacter))
        {
            payload["triggerCharacter"] = triggerCharacter;
        }

        var result = await CallAsync("textDocument/completion", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineCompletions);
    }

    /// <summary>Asks what the identifier at an offset into a module's live source is.</summary>
    public async Task<EngineHover?> HoverAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        int offset,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);
        payload["offset"] = offset;

        var result = await CallAsync("textDocument/hover", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineHover);
    }

    /// <summary>Asks for the call tip at an offset into a module's live source.</summary>
    public async Task<EngineSignatureHelp?> SignatureHelpAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        int offset,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);
        payload["offset"] = offset;

        var result = await CallAsync("textDocument/signatureHelp", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineSignatureHelp);
    }

    /// <summary>Asks what Enter should leave behind, given the text just after the newline.</summary>
    /// <param name="settings">
    /// The developer's typing choices, sent with the request. The engine used to hold these as
    /// constants and the dialog's switches did nothing at all: block layout and both comment
    /// options were offered, persisted, echoed to this shim and reported by the api, and never
    /// reached the code that acts on them (2026-08-08).
    /// </param>
    public async Task<EngineSmartEnter?> SmartEnterAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        int offset,
        ProductSettings settings,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);
        var typing = new Dictionary<string, object>
        {
            ["offset"] = offset,
            ["blockLayout"] = settings.BlockLayout,
            ["continueCommentOnNewline"] = settings.ContinueCommentOnNewline,
            ["mirrorCommentSpacing"] = settings.MirrorCommentSpacing,
            // One indent level as the EDITOR writes it, so smart Enter and the developer's own
            // typing agree. Pressing Enter after a plain line and after `If ... Then` used to
            // produce different whitespace in the same file. Spaces, always: VBA's code store
            // will not hold a tab, and expands any it is handed.
            [
                "indentUnit"
            ] = new string(' ', Math.Clamp(settings.FormatIndentSize, 1, 16))
        };

        foreach (var (key, value) in typing)
        {
            payload[key] = value;
        }

        // The typing settings on the wire, because they are the half nobody can see: the engine
        // holds no state, so an answer that ignores a setting is indistinguishable from a
        // setting that never arrived.
        Log.Verbose($"engine: smartEnter layout {settings.BlockLayout}, indentUnit {settings.FormatIndentSize} spaces");

        var result = await CallAsync("textDocument/smartEnter", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineSmartEnter);
    }

    /// <summary>
    /// Asks for the quick fixes offered over a span of a module's live source. No findings travel
    /// with the request: the engine resolves fixes from the analysis it holds, which carries fix
    /// data the surface never saw.
    /// </summary>
    public async Task<EngineCodeActions?> CodeActionsAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        int start,
        int end,
        CancellationToken cancellation,
        string? declareVariablePosition = null
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);
        payload["start"] = start;
        payload["end"] = end;

        if (!string.IsNullOrEmpty(declareVariablePosition))
        {
            payload["declareVariablePosition"] = declareVariablePosition;
        }

        var result = await CallAsync("textDocument/codeAction", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineCodeActions);
    }

    /// <summary>
    /// Asks which of the lightbulb's candidate refactorings would go through at a module's live
    /// text: each one's own planner, run without keeping the result. The verdicts come back in the
    /// candidates' order.
    /// </summary>
    public async Task<EngineRefactorings?> RefactoringsAsync(
        string projectId,
        string moduleName,
        string moduleType,
        EngineRefactorCandidate[] candidates,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);
        payload["candidates"] = candidates;

        var result = await CallAsync("textDocument/refactorings", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineRefactorings);
    }

    /// <summary>
    /// Asks where the identifier at an offset is declared, or everywhere it is used. One method
    /// for both because the request and the answer are the same shape; the engine names which.
    /// </summary>
    /// <param name="waiting">
    /// Whether a person is waiting for the answer: Go to Definition and Find All References.
    /// False for a lens's count, which paints itself when it arrives, so a hover can go in
    /// front of a screen of them.
    /// </param>
    public async Task<EngineLocations?> NavigateAsync(
        string method,
        string projectId,
        string moduleName,
        string moduleType,
        int offset,
        bool includeDeclaration,
        CancellationToken cancellation,
        bool waiting = true,
        bool excludeReturnAssignments = false
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);
        payload["offset"] = offset;
        payload["includeDeclaration"] = includeDeclaration;

        if (excludeReturnAssignments)
        {
            payload["excludeReturnAssignments"] = true;
        }

        var result = await CallAsync(
            method,
            payload,
            cancellation,
            waiting ? null : CallKind.Background
        ).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineLocations);
    }

    /// <summary>
    /// Asks what a rename would make of every module it touches. Whole module texts come back,
    /// because a module with no tab open has no editor to apply an edit list to.
    /// </summary>
    public async Task<EngineRename?> RenameAsync(
        string projectId,
        string moduleName,
        string moduleType,
        int offset,
        string newName,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);
        payload["offset"] = offset;
        payload["newName"] = newName;

        var result = await CallAsync("textDocument/rename", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineRename);
    }

    /// <summary>
    /// Asks what lifting the selected lines into their own procedure would make of the module.
    ///
    /// Lines rather than an offset span, because extraction is a statement operation: the surface
    /// selects text, and half a statement cannot become a procedure. Whole module text back, for
    /// the reason rename gives.
    /// </summary>
    public async Task<EngineExtractMethod?> ExtractMethodAsync(
        string projectId,
        string moduleName,
        string moduleType,
        int startLine,
        int endLine,
        string newName,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);
        payload["startLine"] = startLine;
        payload["endLine"] = endLine;
        payload["newName"] = newName;

        var result = await CallAsync("textDocument/extractMethod", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineExtractMethod);
    }

    /// <summary>
    /// Asks what turning a local into a parameter would make of the procedure and its callers.
    /// </summary>
    public async Task<EngineIntroduceParameter?> IntroduceParameterAsync(
        string projectId,
        string moduleName,
        string moduleType,
        int offset,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);
        payload["offset"] = offset;

        var result = await CallAsync("workspace/introduceParameter", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineIntroduceParameter);
    }

    /// <summary>
    /// Asks what moving a procedure into another module would make of every module it touches.
    /// </summary>
    public async Task<EngineMoveToModule?> MoveToModuleAsync(
        string projectId,
        string moduleName,
        string moduleType,
        int offset,
        string targetModule,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);
        payload["offset"] = offset;
        payload["targetModule"] = targetModule;

        var result = await CallAsync("workspace/moveToModule", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineMoveToModule);
    }

    /// <summary>
    /// Asks what replacing a local with what it was assigned would make of the module.
    /// </summary>
    public async Task<EngineInlineVariable?> InlineVariableAsync(
        string projectId,
        string moduleName,
        string moduleType,
        int offset,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);
        payload["offset"] = offset;

        var result = await CallAsync("textDocument/inlineVariable", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineInlineVariable);
    }

    /// <summary>
    /// Asks what naming the expression over a span would make of the module. Offsets rather than
    /// lines: an expression is part of a line, and rounding a selection to whole lines is what
    /// this must not do.
    /// </summary>
    public async Task<EngineExtractVariable?> ExtractVariableAsync(
        string projectId,
        string moduleName,
        string moduleType,
        int startOffset,
        int endOffset,
        string newName,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);
        payload["startOffset"] = startOffset;
        payload["endOffset"] = endOffset;
        payload["newName"] = newName;

        var result = await CallAsync("textDocument/extractVariable", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineExtractVariable);
    }

    /// <summary>
    /// Asks what putting a property pair in front of one module variable would make of the module.
    /// Whole text back, for the reason rename gives.
    /// </summary>
    public async Task<EngineEncapsulateField?> EncapsulateFieldAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string fieldName,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);
        payload["fieldName"] = fieldName;

        var result = await CallAsync("textDocument/encapsulateField", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineEncapsulateField);
    }

    /// <summary>
    /// Asks for the stubs a class owes the interfaces it declares. Whole module text back, for the
    /// reason rename gives.
    /// </summary>
    public async Task<EngineImplementInterface?> ImplementInterfaceAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? interfaceName,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source: null);

        if (interfaceName is { Length: > 0 })
        {
            payload["interfaceName"] = interfaceName;
        }

        var result = await CallAsync("textDocument/implementInterface", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineImplementInterface);
    }

    /// <summary>
    /// Asks what renaming a MODULE would make of every module that mentions it. Whole texts, and
    /// nothing written: the caller can still refuse on a name the host will not accept.
    /// </summary>
    public async Task<EngineRename?> RenameModuleAsync(
        string projectId,
        string moduleName,
        string newName,
        CancellationToken cancellation
    )
    {
        var payload = new Dictionary<string, object>
        {
            ["projectId"] = projectId,
            ["moduleName"] = moduleName,
            ["newName"] = newName
        };

        var result = await CallAsync("workspace/renameModule", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineRename);
    }

    /// <summary>Asks for a module's colouring: the type references and host globals it holds.</summary>
    public async Task<EngineSemanticTokens?> SemanticTokensAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);

        var result = await CallAsync("textDocument/semanticTokens", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineSemanticTokens);
    }

    /// <summary>Asks for the case corrections over a span of a module's live source.</summary>
    public async Task<EngineTextEdits?> CanonicalCaseAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        int start,
        int end,
        bool single,
        bool completeHeader,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);
        payload["start"] = start;
        payload["end"] = end;
        payload["single"] = single;
        payload["completeHeader"] = completeHeader;

        var result = await CallAsync("textDocument/canonicalCase", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineTextEdits);
    }

    /// <summary>Asks for the paired loop-iterator rename after an edit at an offset.</summary>
    public async Task<EngineTextEdits?> LoopSyncAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        int offset,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);
        payload["offset"] = offset;

        var result = await CallAsync("textDocument/loopSync", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineTextEdits);
    }

    /// <summary>
    /// Asks for a module's procedures. The source is optional: given for the module being
    /// edited, omitted to answer from the engine's seeded copy.
    /// </summary>
    /// <summary>The objects a module can handle events of, and their events (#101).</summary>
    public async Task<EngineCodeObjects?> CodeObjectsAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);

        var result = await CallAsync("textDocument/codeObjects", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineCodeObjects);
    }

    public async Task<EngineOutline?> OutlineAsync(
        string projectId,
        string moduleName,
        string moduleType,
        string? source,
        CancellationToken cancellation
    )
    {
        var payload = ModulePayload(projectId, moduleName, moduleType, source);

        var result = await CallAsync("textDocument/outline", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineOutline);
    }

    /// <summary>
    /// Finds text across the modules the engine holds, scoped to one module, one project, or
    /// everything open. The engine searches its live copies, so the results describe the text
    /// as it stands, unsaved edits included.
    /// </summary>
    public async Task<EngineSearchResult?> SearchAsync(
        string scope,
        string? projectId,
        string? module,
        string query,
        bool matchCase,
        bool wholeWord,
        bool regex,
        bool codeOnly,
        bool preserveCase,
        string? replacement,
        CancellationToken cancellation
    )
    {
        var payload = new Dictionary<string, object>
        {
            ["scope"] = scope,
            ["query"] = query,
            ["matchCase"] = matchCase,
            ["wholeWord"] = wholeWord,
            ["regex"] = regex,
            ["codeOnly"] = codeOnly,
            ["preserveCase"] = preserveCase
        };

        // With a replacement the engine answers what each match becomes, so a pattern's
        // groups are worked out by the engine that matched them and by nothing else.
        if (replacement is not null)
        {
            payload["replacement"] = replacement;
        }

        if (projectId is not null)
        {
            payload["projectId"] = projectId;
        }

        if (module is not null)
        {
            payload["module"] = module;
        }

        var result = await CallAsync("workspace/search", payload, cancellation).ConfigureAwait(false);
        return result?.Deserialize(EngineJsonContext.Default.EngineSearchResult);
    }

    /// <summary>
    /// Streams a module's live text, whole or as edits, as a notification: no id, no answer,
    /// and its place in the pipe's order is its meaning. The same one-at-a-time gate the calls
    /// use keeps it ordered among them, and the wait is registered before this returns, so a
    /// request made a moment later cannot overtake the text it is about.
    /// </summary>
    public void NotifyDidChange(
        string projectId,
        string moduleName,
        string? source,
        EngineTextEdit[]? edits,
        int? length = null
    )
    {
        var payload = new Dictionary<string, object>
        {
            ["projectId"] = projectId,
            ["moduleName"] = moduleName
        };

        if (source is not null)
        {
            payload["source"] = source;
        }

        else if (edits is not null && edits.Length > 0)
        {
            payload["edits"] = edits;

            // The surface's length once these apply: the engine drops a mirror that disagrees
            // rather than keep answering about text nobody holds (#105).
            if (length is { } expected)
            {
                payload["length"] = expected;
            }
        }

        else
        {
            return;
        }

        var request = new Dictionary<string, object>
        {
            ["jsonrpc"] = "2.0",
            ["method"] = "textDocument/didChange",
            ["params"] = payload
        };

        var serialized = new Lazy<Task<string>>(
            () => Task.Run(() => JsonSerializer.Serialize(request, EngineJsonContext.Default.DictionaryStringObject))
        );

        if (QuickLane() is not { } quick)
        {
            _ = SendNotificationAsync(serialized);
            return;
        }

        // To both lanes, each place in line taken before this returns and under one lock, so the
        // edit is in the same position among the seeds and the other edits in both.
        Task<bool> sent;
        Task<bool> mirrored;

        lock (_sameOrder)
        {
            sent = SendNotificationAsync(serialized);
            mirrored = quick.SendNotificationAsync(serialized);
        }

        _ = RetireIfTheLanesPartAsync(quick, "textDocument/didChange", sent, mirrored);
    }

    private async Task<bool> SendNotificationAsync(Lazy<Task<string>> serializedLine)
    {
        var writer = _writer;

        if (_disposed || _broken || writer is null)
        {
            return false;
        }

        try
        {
            // A BARRIER, not a message in a queue: everything asked after this must be answered
            // about the text it carries, so nothing may be let past it. The place in line is
            // taken here, synchronously, on the caller's thread - which is what orders it.
            // Exceeds the 30s request pipeDeadline so typing during a heavy diagnostics pass on a
            // large module waits for the pass to finish instead of dropping didChange and retiring
            // the quick lane.
            using var enterDeadline = new CancellationTokenSource(TimeSpan.FromSeconds(35));
            await _oneCall
                .EnterAsync(CallKind.Barrier, enterDeadline.Token)
                .ConfigureAwait(false);

            try
            {
                if (_disposed || _broken)
                {
                    return false;
                }

                // SERIALISED ON THE POOL ONCE FOR BOTH LANES, NOT ON THE CALLER. The caller is
                // the host thread, and a whole module's text - the first edit to a module sends
                // it (#105) - is 1.5MB of JSON escaping at VBA's per-module ceiling: 57ms of the
                // developer's keystroke where it ran before the queue (measured 2026-10-13).
                var line = await serializedLine.Value.ConfigureAwait(false);

                var wrote = false;

                try
                {
                    using var writeDeadline = new CancellationTokenSource(TimeSpan.FromSeconds(10));
                    await writer
                        .WriteLineAsync(line.AsMemory(), writeDeadline.Token)
                        .ConfigureAwait(false);
                    wrote = true;
                }

                catch
                {
                    if (!wrote)
                    {
                        _broken = true;
                    }

                    throw;
                }
            }

            finally
            {
                _oneCall.Leave();
            }

            return true;
        }

        catch (Exception ex)
        {
            Log.Info($"engine: didChange could not be sent ({ex.GetType().Name})");
            return false;
        }
    }

    /// <summary>
    /// The questions the quick lane answers: the ones a person is waiting for that read the
    /// seeded modules and the live text and NOTHING ELSE the engine holds.
    ///
    /// That last part is why this is shorter than the interactive list below. A quick fix is
    /// resolved from the last diagnostics answer, which only the first process has, and the
    /// refactoring verdicts are worked out from the same index the refactorings use. Those stay
    /// where the analysis is. Add a method here only after reading its handler in
    /// engine/src/dispatcher.ts: it may touch the seeded modules, the live text and the
    /// project's references, all of which both lanes are given, and nothing more.
    /// </summary>
    private static bool AnswersOnTheQuickLane(string method) =>
        method is "textDocument/completion"
            or "textDocument/hover"
            or "textDocument/signatureHelp"
            or "textDocument/canonicalCase"
            or "textDocument/smartEnter"
            or "textDocument/loopSync"
            // Read the seeded modules and the live text through the dispatcher's own symbol index,
            // not the analysis worker's. On the first process they waited out a whole-module
            // diagnostics pass, which is fifteen seconds at VBA's ceiling, and the host gave up
            // after eight (2026-12-06).
            or "textDocument/definition"
            or "textDocument/references"
            or "textDocument/outline"
            or "workspace/search"
            or "powerQuery/analyze"
            or "powerQuery/format";

    /// <summary>
    /// What both lanes must be told, because it sets what the quick lane's answers are read
    /// from: a project's modules and references, a project going away, and (as a notification,
    /// see <see cref="NotifyDidChange"/>) a module's live text.
    /// </summary>
    private static bool ChangesWhatBothLanesHold(string method) =>
        method is "project/open" or "project/close" or "workspace/setLocale";

    /// <summary>The second process, while it is there to be used.</summary>
    private EngineClient? QuickLane()
    {
        var quick = _quick;

        if (quick is null)
        {
            return null;
        }

        if (quick.IsRunning)
        {
            return quick;
        }

        Retire(quick, "its process is gone");
        return null;
    }

    /// <summary>
    /// Stops using the second process, for the rest of the session. Everything goes back down
    /// the one lane, slower behind a pass and never wrong. Said once, in the log.
    /// </summary>
    private void Retire(EngineClient quick, string why)
    {
        if (Interlocked.CompareExchange(ref _quick, null, quick) != quick)
        {
            return;
        }

        Log.Warn(
            $"engine: the quick lane is retired ({why}); hover and completions will wait their turn behind analysis"
        );
        _ = Task.Run(
            async () =>
            {
                try
                {
                    await quick
                        .DisposeAsync()
                        .ConfigureAwait(false);
                }

                catch (Exception)
                {
                    // Its job object ends the process when this one goes.
                }
            }
        );
    }

    /// <summary>
    /// A change that reached one lane and not the other leaves them holding different things, and
    /// a quick lane that holds something else answers about text nobody is looking at. It is not
    /// repaired: it is retired, and the first process answers alone.
    /// </summary>
    private async Task RetireIfTheLanesPartAsync<T>(EngineClient quick, string method, Task<T> sent, Task<T> mirrored)
    {
        var reached = await Reached(sent).ConfigureAwait(false);
        var reachedTheOther = await Reached(mirrored).ConfigureAwait(false);

        if (reached != reachedTheOther)
        {
            Retire(quick, $"{method} reached {(reached ? "the first lane and not it" : "it and not the first lane")}");
        }

        static async Task<bool> Reached(Task<T> call)
        {
            try
            {
                // A refusal answers null and a failed notification answers false: both "no".
                return await call.ConfigureAwait(false) is { } answer && answer is not false;
            }

            catch (Exception)
            {
                return false;
            }
        }
    }

    /// <summary>
    /// What each method is to the gate. Named one by one rather than by pattern, and anything
    /// unrecognised is a BARRIER: a method nobody has classified is one whose effect on the
    /// engine nobody has thought about, and the safe reading of that is "do not move it".
    ///
    /// Interactive means a person is waiting with their hands on the keyboard. Background means
    /// the answer paints itself whenever it arrives. Everything that seeds, closes, renames or
    /// otherwise changes what the engine holds is a barrier, because a query moved in front of
    /// one would be answered about a project that no longer exists or does not exist yet.
    /// </summary>
    private static CallKind KindOf(string method) => method switch
    {
        "textDocument/completion" => CallKind.Interactive,
        "textDocument/hover" => CallKind.Interactive,
        "textDocument/signatureHelp" => CallKind.Interactive,
        "textDocument/canonicalCase" => CallKind.Interactive,
        "textDocument/smartEnter" => CallKind.Interactive,
        "textDocument/codeAction" => CallKind.Interactive,
        // The lightbulb's other half, a pure read of the live text exactly as codeAction is. Left
        // unnamed it was a BARRIER, so every caret settle queued behind whatever analysis pass
        // was waiting and held every keystroke's completion behind itself (2026-09-10).
        "textDocument/refactorings" => CallKind.Interactive,
        // A pure read of a build-time table; it depends on no seeded state and moves none.
        "analysis/rules" => CallKind.Interactive,
        "textDocument/loopSync" => CallKind.Interactive,
        // Go to Definition and Find All References: pure reads a person waits on. A lens's
        // count asks the same question as Background; see NavigateAsync.
        "textDocument/definition" => CallKind.Interactive,
        "textDocument/references" => CallKind.Interactive,
        "workspace/search" => CallKind.Interactive,
        "textDocument/diagnostics" => CallKind.Background,
        "textDocument/semanticTokens" => CallKind.Background,
        // User-triggered Explorer unfolding and Outline pane updates wait directly on this answer (#562).
        "textDocument/outline" => CallKind.Interactive,
        "powerQuery/format" => CallKind.Interactive,
        "powerQuery/analyze" => CallKind.Background,
        // Everything else - initialize, project/open, project/close, debug/liveSource, the
        // renames, workspace/search, the knowledge routes, shutdown - keeps its place.
        _ => CallKind.Barrier
    };

    /// <summary>
    /// One call, sent down the lane it belongs to: the quick one for what a person is waiting
    /// on, both for what changes what they hold, this one for everything else.
    /// </summary>
    /// <param name="kind">The gate's reading of this call, when it is not the method's own.</param>
    private Task<JsonElement?> CallAsync(
        string method,
        Dictionary<string, object> parameters,
        CancellationToken cancellation,
        CallKind? kind = null
    )
    {
        if (QuickLane() is not { } quick)
        {
            return SendAsync(method, parameters, cancellation, kind, offloadWork: ChangesWhatBothLanesHold(method));
        }

        // Background CodeLens reference counts stay on the main lane so they never head-of-line
        // block interactive hovers or completions on the quick lane.
        if (
            AnswersOnTheQuickLane(method)
            && !(string.Equals(method, "textDocument/references", StringComparison.Ordinal)
                && kind == CallKind.Background)
        )
        {
            return CallQuickOrFallbackAsync(quick, method, parameters, kind, cancellation);
        }

        if (!ChangesWhatBothLanesHold(method))
        {
            return SendAsync(method, parameters, cancellation, kind);
        }

        // Each takes its place in its own queue before it first waits, so under the lock the two
        // places are taken together. Serialize `parameters` once and share the JSON across both
        // lanes so multi-megabyte `project/open` payloads are never serialized twice.
        var sharedParams = new Lazy<Task<string>>(
            () => Task.Run(() => JsonSerializer.Serialize(parameters, EngineJsonContext.Default.DictionaryStringObject))
        );
        Task<JsonElement?> answer;
        Task<JsonElement?> mirrored;

        lock (_sameOrder)
        {
            answer = SendAsync(method, parameters, cancellation, offloadWork: true, sharedParams: sharedParams);
            mirrored = quick.SendAsync(method, parameters, cancellation, offloadWork: true, sharedParams: sharedParams);
        }

        _ = RetireIfTheLanesPartAsync(quick, method, answer, mirrored);
        return answer;
    }

    /// <summary>
    /// Routes a read-only interactive query to the quick lane and transparently retries once on the
    /// main lane if the quick lane's pipe broke mid-call (#576).
    /// </summary>
    private async Task<JsonElement?> CallQuickOrFallbackAsync(
        EngineClient quick,
        string method,
        Dictionary<string, object> parameters,
        CallKind? kind,
        CancellationToken cancellation
    )
    {
        try
        {
            var result = await quick
                .SendAsync(method, parameters, cancellation, kind)
                .ConfigureAwait(false);

            if (result is null && !quick.IsRunning && !cancellation.IsCancellationRequested)
            {
                Retire(quick, $"{method} found its process gone");
                return await SendAsync(method, parameters, cancellation, kind).ConfigureAwait(false);
            }

            return result;
        }

        catch (Exception ex) when (
            !cancellation.IsCancellationRequested
            && !quick.IsRunning
            && ex is IOException or JsonException or InvalidOperationException or OperationCanceledException
        )
        {
            Retire(quick, $"{method} failed because its process is gone");
            return await SendAsync(method, parameters, cancellation, kind).ConfigureAwait(false);
        }
    }

    private async Task<JsonElement?> SendAsync(
        string method,
        Dictionary<string, object> parameters,
        CancellationToken cancellation,
        CallKind? kind = null,
        bool offloadWork = false,
        Lazy<Task<string>>? sharedParams = null
    )
    {
        var writer = _writer;
        var reader = _reader;

        if (_disposed || _broken || writer is null || reader is null)
        {
            return null;
        }

        var id = Interlocked.Increment(ref _nextId);

        var request = new Dictionary<string, object>
        {
            ["jsonrpc"] = "2.0",
            ["id"] = id,
            ["method"] = method,
            ["params"] = parameters
        };

        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
        deadline.CancelAfter(TimeSpan.FromSeconds(30));

        // Timed on both sides of the semaphore, deliberately. One request is served at a time,
        // so a method's latency is the wait to get on the pipe PLUS the round trip, and only
        // the second is the analyzer's doing: a diagnostics pass over a large module delays
        // every keystroke's completion request behind it, and one combined figure reports that
        // as slow completions. See EngineCounters.
        var queued = System.Diagnostics.Stopwatch.StartNew();
        await _oneCall
            .EnterAsync(kind ?? KindOf(method), deadline.Token)
            .ConfigureAwait(false);
        queued.Stop();
        var refused = false;

        // TIMED IN EVERY BUILD, not only in a debug one, because the failure this had no words for
        // was a call that stopped answering. A diagnosis of a 64,802-line module cost fifteen
        // seconds for a while (xlide_vscode#45), and nothing said so: the caller gave up, the pass
        // was abandoned before it published, and the only trace was a later pass reporting that
        // nothing had changed. It was found by inference from that, not from anything that named
        // it. A stopwatch is nothing against a round trip over a pipe, and now a slow call says
        // which method it was and how long it took.
        var served = System.Diagnostics.Stopwatch.StartNew();

        try
        {
            if (_disposed || _broken)
            {
                throw new IOException("The engine pipe was closed after a write failure.");
            }

            string line;

            if (sharedParams is not null)
            {
                var paramsJson = await sharedParams.Value
                    .WaitAsync(deadline.Token)
                    .ConfigureAwait(false);
                line =
                    $"{{\"jsonrpc\":\"2.0\",\"id\":{id},\"method\":\"{JsonEncodedText.Encode(method)}\",\"params\":{paramsJson}}}";
            }

            else if (offloadWork)
            {
                line = await Task
                    .Run(
                        () => JsonSerializer.Serialize(request, EngineJsonContext.Default.DictionaryStringObject),
                        deadline.Token
                    )
                    .ConfigureAwait(false);
            }

            else
            {
                line = JsonSerializer.Serialize(request, EngineJsonContext.Default.DictionaryStringObject);
            }

            // Check the caller's deadline before touching the pipe. Once writing begins, finish
            // under an independent write deadline so cancelling a caller cannot leave a partial
            // JSON line on the stream and permanently desynchronise framing.
            deadline.Token.ThrowIfCancellationRequested();

            var wrote = false;

            try
            {
                using var writeDeadline = new CancellationTokenSource(TimeSpan.FromSeconds(10));
                await writer
                    .WriteLineAsync(line.AsMemory(), writeDeadline.Token)
                    .ConfigureAwait(false);
                wrote = true;
            }

            catch (Exception ex)
            {
                if (!wrote)
                {
                    _broken = true;
                    _runtimeFailureDetail ??= BuildRuntimeExitDetail() ?? EngineStartFailure.FromException(ex).Detail;
                    NotifyUnexpectedExit(_runtimeFailureDetail);
                }

                throw;
            }

            /*
             * ONCE THE REQUEST IS WRITTEN, ITS ANSWER IS READ. The caller's deadline stops
             * applying here, and the answer is matched to the request by identifier.
             *
             * THIS IS THE ONE THAT KILLED A SESSION. One request is outstanding at a time and the
             * next line used to be taken as this call's answer, on the caller's own token. A
             * caller whose deadline expired after its request went out - a live diagnosis at five
             * seconds, a page request at eight, both reachable on a large module where a single
             * call is over a second - abandoned an answer that was still coming. The next call
             * then read THAT one, and the next read the one before it: the pipe was off by one
             * for the rest of the session, permanently.
             *
             * What that looks like is not a stall. Every answer belongs to the previous question,
             * so `project/open` is told "No current sources for this project, send project/open
             * first", the seed's facts arrive somewhere that expected diagnostics, and the pass
             * dies on a null. The Problems pane keeps whatever it last had and never changes
             * again - "the analyzer stopped working", reported by the owner while typing in a
             * 64,802-line module (2026-08-21, log lines at 20:20:49 onward).
             *
             * So: the read finishes on the PIPE's deadline, not the caller's, and a line whose id
             * is not ours is a leftover from a call that gave up - skipped, said once, and the
             * pipe is back in step instead of broken for good.
             */
            using var pipeDeadline = method == "shutdown"
                ? CancellationTokenSource.CreateLinkedTokenSource(cancellation)
                : new CancellationTokenSource(TimeSpan.FromSeconds(30));

            if (method == "shutdown")
            {
                pipeDeadline.CancelAfter(TimeSpan.FromSeconds(30));
            }

            JsonDocument? document = null;

            try
            {
                while (document is null)
                {
                    var response = await reader
                        .ReadLineAsync(pipeDeadline.Token)
                        .ConfigureAwait(false);

                    if (response is null)
                    {
                        throw new IOException("The engine closed the connection.");
                    }

                    var candidate = JsonDocument.Parse(response);
                    var answered = candidate.RootElement.TryGetProperty("id", out var answeredId)
                        && answeredId.ValueKind == JsonValueKind.Number
                        && answeredId.TryGetInt32(out var number)
                        ? number
                        : (int?)null;

                    if (answered == id || (answered is null && candidate.RootElement.TryGetProperty("error", out _)))
                    {
                        document = candidate;
                        continue;
                    }

                    var notificationMethod = answered is null
                        && candidate.RootElement.TryGetProperty("method", out var m)
                        ? m.GetString()
                        : null;
                    candidate.Dispose();

                    if (answered is null)
                    {
                        Log.Verbose(
                            $"engine: ignoring id-less message ({notificationMethod ?? "notification"}) while waiting for {id} ({method})"
                        );
                    }

                    else
                    {
                        Log.Warn(
                            $"engine: an answer to request {answered} arrived while waiting for {id} ({method}); "
                                + "it belonged to a call that gave up, and was dropped rather than read as this one's"
                        );
                    }
                }
            }

            catch (Exception ex) when (
                ex is OperationCanceledException
                    or IOException
                    or JsonException
                    or InvalidOperationException
            )
            {
                // A timed-out, closed, or malformed read leaves the pipe framing unknown (or the
                // child process wedged), so flip IsRunning to false and let AnalysisService restart it.
                _broken = true;
                _runtimeFailureDetail ??= BuildRuntimeExitDetail() ?? EngineStartFailure.FromException(ex).Detail;
                NotifyUnexpectedExit(_runtimeFailureDetail);
                throw;
            }

            using (document)
            {
                if (document.RootElement.TryGetProperty("error", out var error))
                {
                    var message = error.TryGetProperty("message", out var text) ? text.GetString() : "unknown";
                    Log.Warn($"engine: {method} refused: {message}");
                    refused = true;
                    return null;
                }

                return document.RootElement.TryGetProperty("result", out var result) ? result.Clone() : null;
            }
        }

        finally
        {
            _oneCall.Leave();

            // In the finally, so a cancelled or thrown call is counted too. A perf hunt that
            // silently drops the calls that went wrong is reading the healthy half only.
            served.Stop();

            if (served.ElapsedMilliseconds >= SlowAnswerMs)
            {
                Log.Warn(
                    $"engine: {method} took {served.ElapsedMilliseconds}ms to answer"
                        + (cancellation.IsCancellationRequested
                            ? ", and whoever asked had already given up on it"
                            : string.Empty)
                );
            }

            // The quick lane's copy of a seed or a close is counted under its own name, so the
            // method's own row still reads one call per call.
            Diagnostics.EngineCounters.Record(
                _isQuickLane && !AnswersOnTheQuickLane(method) ? $"{method} (quick lane)" : method,
                queued.ElapsedMilliseconds,
                served.ElapsedMilliseconds,
                refused
            );
        }
    }

    public async ValueTask DisposeAsync()
    {
        _shuttingDown = true;

        var exitedHandler = Interlocked.Exchange(ref _runtimeExitedHandler, null);

        if (exitedHandler is not null && _process is { } watchedProcess)
        {
            try
            {
                watchedProcess.Exited -= exitedHandler;
            }

            catch (Exception) { }
        }

        var quickTask = Interlocked.Exchange(ref _quick, null) is { } quickLane
            ? quickLane
                .DisposeAsync()
                .AsTask()
            : Task.CompletedTask;

        var mainShutdown = Task.Run(
            async () =>
            {
                try
                {
                    if (IsRunning)
                    {
                        using var quick = new CancellationTokenSource(TimeSpan.FromMilliseconds(1500));
                        await CallAsync("shutdown", [], quick.Token).ConfigureAwait(false);
                    }
                }

                catch (Exception)
                {
                    // Shutting down politely is a courtesy. The job object below is the guarantee.
                }
            }
        );

        await Task
            .WhenAll(quickTask, mainShutdown)
            .ConfigureAwait(false);

        _disposed = true;

        var writer = Interlocked.Exchange(ref _writer, null);
        var reader = Interlocked.Exchange(ref _reader, null);
        var pipe = Interlocked.Exchange(ref _pipe, null);
        var process = Interlocked.Exchange(ref _process, null);
        var job = Interlocked.Exchange(ref _job, null);

        try
        {
            if (process is { HasExited: false })
            {
                process.Kill(entireProcessTree: true);
            }
        }

        catch (Exception)
        {
            // Already gone.
        }

        try
        {
            writer?.Dispose();
        }

        catch (Exception) { }

        try
        {
            reader?.Dispose();
        }

        catch (Exception) { }

        try
        {
            pipe?.Dispose();
        }

        catch (Exception) { }

        process?.Dispose();
        job?.Dispose();
    }
}
