using System.IO.Pipes;
using Xlide.Vbe.Core.Standalone;
using System.Text.Json;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Standalone;

/// <summary>
/// Where xlide.exe finds this session: a named pipe, <c>xlide-page-&lt;host pid&gt;</c>, that
/// carries the editor page's messages to a window outside Office (docs/standalone-window.md).
///
/// WHO MAY CONNECT. The page's messages can do everything the editor can - write any module, run
/// any procedure - so the pipe is not open to whoever finds it. Two checks, both on facts the
/// kernel keeps rather than on anything the client says:
///
///  - The pipe is created current-user-only, so another account's process cannot open it.
///  - The connecting process's executable must be the xlide.exe installed beside this shim.
///    Anything else is disconnected before a single frame is read.
///
/// The second is what keeps the pipe from being a way around the switch that guards the xlide
/// api (off by default): a process of this user that is not xlide.exe gets nothing here.
///
/// ONE WINDOW AT A TIME. The pipe has a single instance; while xlide.exe is connected there is no
/// instance to connect to, and a second xlide.exe is told the session is taken.
///
/// THREADS. Accepting and reading happen on one thread of this class's own, and nothing read is
/// acted on there: every frame goes to the host thread through <c>runOnHost</c>, in order.
/// </summary>
internal sealed class PagePipeServer : IDisposable
{
    private readonly string _pipeName;
    private readonly string _expectedClient;
    private readonly Func<Action, bool> _runOnHost;
    private readonly Action<RemotePage> _connected;
    private readonly Action<RemotePage> _disconnected;
    private readonly CancellationTokenSource _stopping = new();
    private readonly Thread _thread;

    private PagePipeServer(
        string expectedClient,
        Func<Action, bool> runOnHost,
        Action<RemotePage> connected,
        Action<RemotePage> disconnected)
    {
        _pipeName = PageFrames.PipeName(Environment.ProcessId);
        _expectedClient = expectedClient;
        _runOnHost = runOnHost;
        _connected = connected;
        _disconnected = disconnected;
        _thread = new Thread(Run) { IsBackground = true, Name = "xlide page pipe" };
    }

    /// <summary>The installed xlide.exe a connection must come from, beside the shared folder.</summary>
    public static string? ExpectedClientPath(string? sharedDirectory) =>
        sharedDirectory is { Length: > 0 } ? Path.GetFullPath(Path.Combine(sharedDirectory, "xlide.exe")) : null;

    /// <summary>
    /// Starts listening. <paramref name="connected"/> and <paramref name="disconnected"/> are
    /// raised on the host thread. Returns null when there is no install folder to check a client
    /// against, which leaves the pipe closed rather than open to anybody.
    /// </summary>
    public static PagePipeServer? Start(
        string? sharedDirectory,
        Func<Action, bool> runOnHost,
        Action<RemotePage> connected,
        Action<RemotePage> disconnected)
    {
        if (ExpectedClientPath(sharedDirectory) is not { } expected)
        {
            Log.Warn("standalone: no install folder, so the pipe for xlide.exe stays closed");
            return null;
        }

        var server = new PagePipeServer(expected, runOnHost, connected, disconnected);
        server._thread.Start();
        Log.Info($@"standalone: listening on \\.\pipe\{server._pipeName} for {expected}");
        return server;
    }

    private void Run()
    {
        var token = _stopping.Token;
        while (!token.IsCancellationRequested)
        {
            NamedPipeServerStream pipe;
            try
            {
                pipe = new NamedPipeServerStream(
                    _pipeName,
                    PipeDirection.InOut,
                    maxNumberOfServerInstances: 1,
                    PipeTransmissionMode.Byte,
                    PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // Another process already holds the name - it cannot be this session's, since
                // the name carries this process id - or the instance is still being torn down.
                // Either way, waiting and trying again is all there is.
                Log.Warn($"standalone: could not create the pipe ({ex.Message}); trying again shortly");
                if (token.WaitHandle.WaitOne(2000))
                {
                    return;
                }

                continue;
            }

            try
            {
                pipe.WaitForConnectionAsync(token).GetAwaiter().GetResult();
            }
            catch (OperationCanceledException)
            {
                pipe.Dispose();
                return;
            }
            catch (IOException ex)
            {
                Log.Warn($"standalone: a connection failed before it was made ({ex.Message})");
                pipe.Dispose();
                continue;
            }

            Serve(pipe, token);
        }
    }

    private void Serve(NamedPipeServerStream pipe, CancellationToken token)
    {
        var clientPid = 0u;
        if (!Win32.GetNamedPipeClientProcessId(pipe.SafePipeHandle.DangerousGetHandle(), out clientPid)
            || Win32.ProcessImagePath(clientPid) is not { } clientPath
            || !string.Equals(Path.GetFullPath(clientPath), _expectedClient, StringComparison.OrdinalIgnoreCase))
        {
            Log.Warn($"standalone: refused a connection from process {clientPid}, which is not {_expectedClient}");
            Disconnect(pipe);
            return;
        }

        Log.Info($"standalone: xlide.exe connected (process {clientPid})");

        var page = new RemotePage(pipe, clientPid, reason =>
        {
            // The writer gave up: xlide.exe stopped reading or went away. Closing the pipe ends
            // the read loop below, which is what reports the disconnect - once, from one place.
            Log.Info($"standalone: writing to xlide.exe stopped ({reason?.Message ?? "closed"})");
            try
            {
                pipe.Dispose();
            }
            catch (Exception ex) when (ex is IOException or ObjectDisposedException)
            {
            }
        });

        page.PostHello();

        var attached = _runOnHost(() => _connected(page));
        if (!attached)
        {
            page.Notice("The editor in this Office session has not started yet. Open the Visual Basic "
                + "Editor there (Alt+F11), then open xlide again.");

            // The notice is queued; give the writer a moment to put it on the wire before the
            // pipe closes under it.
            Thread.Sleep(200);
            page.Dispose();
            return;
        }

        try
        {
            ReadFrames(page, pipe, token);
        }
        finally
        {
            if (!_runOnHost(() => _disconnected(page)))
            {
                // No host thread to hand it to (the session is stopping): close it from here.
                page.Dispose();
            }

            // The instance is let go here as well, not only when the host thread gets round to
            // the page: the pipe has one instance, and the next xlide.exe can only be listened
            // for once this one is gone. Disposing twice is harmless.
            try
            {
                pipe.Dispose();
            }
            catch (Exception ex) when (ex is IOException or ObjectDisposedException)
            {
            }

            Log.Info($"standalone: xlide.exe disconnected (process {clientPid})");
        }
    }

    private void ReadFrames(RemotePage page, NamedPipeServerStream pipe, CancellationToken token)
    {
        var reader = new FrameReader(pipe);
        while (!token.IsCancellationRequested)
        {
            JsonDocument? frame;
            try
            {
                frame = reader.Next();
            }
            catch (Exception ex) when (ex is IOException or ObjectDisposedException or JsonException or InvalidDataException)
            {
                Log.Info($"standalone: the pipe closed ({ex.GetType().Name}: {ex.Message})");
                return;
            }

            if (frame is null)
            {
                return;
            }

            using (frame)
            {
                if (!Dispatch(page, frame.RootElement))
                {
                    return;
                }
            }
        }
    }

    /// <summary>Acts on one frame. False ends the connection.</summary>
    private bool Dispatch(RemotePage page, JsonElement frame)
    {
        if (frame.ValueKind != JsonValueKind.Object
            || !frame.TryGetProperty("k", out var kindElement)
            || kindElement.ValueKind != JsonValueKind.String)
        {
            Log.Warn("standalone: a frame without a kind; closing the connection");
            return false;
        }

        switch (kindElement.GetString())
        {
            case PageFrames.Hello:
                var version = frame.TryGetProperty("version", out var v) && v.TryGetInt32(out var number) ? number : 0;
                if (version != PageFrames.ProtocolVersion)
                {
                    Log.Warn($"standalone: xlide.exe speaks protocol {version}, this shim {PageFrames.ProtocolVersion}");
                    page.Notice("This xlide window and the add-in in Office are from different releases. "
                        + "Restart Office so both are the installed version.");
                    return false;
                }

                return true;

            case PageFrames.Page:
                if (frame.TryGetProperty("d", out var data) && data.ValueKind == JsonValueKind.String)
                {
                    var json = data.GetString()!;
                    return Hand(() => page.DeliverPage(json));
                }

                return true;

            case PageFrames.Key:
                if (frame.TryGetProperty("vk", out var vk) && vk.TryGetUInt32(out var key))
                {
                    var shift = frame.TryGetProperty("shift", out var s) && s.ValueKind == JsonValueKind.True;
                    var control = frame.TryGetProperty("ctrl", out var c) && c.ValueKind == JsonValueKind.True;
                    return Hand(() => page.DeliverKey(key, shift, control));
                }

                return true;

            default:
                // A newer xlide.exe may say things this shim does not know. Not an error.
                Log.Verbose($"standalone: ignored a '{kindElement.GetString()}' frame");
                return true;
        }
    }

    private bool Hand(Action action)
    {
        if (_runOnHost(action))
        {
            return true;
        }

        // The surface is being rebuilt or the session is stopping. Dropping the connection is
        // honest: xlide.exe says so and the developer opens it again, where losing a message
        // in silence would leave the page and the module disagreeing.
        Log.Warn("standalone: the host thread could not take a frame; closing the connection");
        return false;
    }

    private static void Disconnect(NamedPipeServerStream pipe)
    {
        try
        {
            pipe.Disconnect();
        }
        catch (Exception ex) when (ex is IOException or InvalidOperationException)
        {
        }

        pipe.Dispose();
    }

    public void Dispose()
    {
        _stopping.Cancel();

        // The read loop is blocked in a read on the pipe; the session disposes the connected
        // page before this, and closing it is what lets the read return.
        if (!_thread.Join(1000))
        {
            Log.Warn("standalone: the pipe thread did not stop within a second");
        }

        _stopping.Dispose();
    }

    /// <summary>The host process name for the window title: Excel, Word, PowerPoint, Access.</summary>
    internal static string HostDisplayName => HostApp.Name switch
    {
        "excel" => "Excel",
        "word" => "Word",
        "powerpoint" => "PowerPoint",
        "access" => "Access",
        "outlook" => "Outlook",
        _ => "Office",
    };
}
