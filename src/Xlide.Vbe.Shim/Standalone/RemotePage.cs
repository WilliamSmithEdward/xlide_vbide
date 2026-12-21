using System.IO.Pipes;
using Xlide.Vbe.Core.Standalone;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.WebView;

namespace Xlide.Vbe.Shim.Standalone;

/// <summary>
/// The editor page in xlide.exe's own window, as the surface sees it: the same messages as the
/// page in the editor's frame, carried over a pipe instead of a browser's message channel.
///
/// Created by <see cref="PagePipeServer"/> when xlide.exe connects, and owned by the session from
/// then on. The surface only borrows it: a surface rebuilt over a new frame takes the same page
/// back, so the window the developer is looking at does not close because the editor's frame
/// changed underneath it.
///
/// Outgoing calls are made on the host thread and only queue a frame; the writer thread does the
/// writing, so a stalled xlide.exe can never stall Excel. Incoming frames are read on the
/// server's thread and handed to the host thread before anything here is raised.
/// </summary>
internal sealed class RemotePage : IPageHost
{
    private readonly NamedPipeServerStream _pipe;
    private readonly FrameWriter _writer;
    private int _disposed;

    public RemotePage(NamedPipeServerStream pipe, uint clientProcessId, Action<Exception?> writeFailed)
    {
        _pipe = pipe;
        ClientProcessId = clientProcessId;
        _writer = new FrameWriter(pipe, "xlide page pipe writer", writeFailed);
    }

    /// <summary>The xlide.exe process on the other end, as the kernel reports it.</summary>
    public uint ClientProcessId { get; }

    public bool IsDisposed => Volatile.Read(ref _disposed) != 0;

    public string DebugName { get; set; } = "standalone";

    public Action<string>? MessageReceived { get; set; }

    /// <summary>
    /// Raised on the host thread with a key xlide.exe claimed for the editor: (virtual key,
    /// shift, control). Already decided on that side from the same tables the in-frame browser
    /// consults, so nothing here waits on a round trip while a key is held.
    /// </summary>
    public Action<uint, bool, bool>? KeyPressed { get; set; }

    public bool PostMessage(string json)
    {
        ArgumentNullException.ThrowIfNull(json);
        if (IsDisposed)
        {
            return false;
        }

        WebView2Surface.MessageTap.Record(DebugName, "toPage", json);
        return _writer.Send(PageFrames.EncodePage(json));
    }

    /// <summary>
    /// Has xlide.exe load the page afresh. Sent each time a surface takes this page, so the
    /// page says ready to that surface and is given everything again.
    /// </summary>
    public void Load() => Send(PageFrames.Encode(PageFrames.Load));

    public void Focus() => Send(PageFrames.Encode(PageFrames.Focus));

    public void Reveal() => Send(PageFrames.Encode(PageFrames.Reveal));

    /// <summary>The window is xlide.exe's to size, so there is nothing to do here.</summary>
    public void SetBounds(PixelRect bounds)
    {
    }

    public void SetZoomFactor(double factor)
    {
        if (!double.IsNaN(factor) && factor > 0)
        {
            Send(PageFrames.EncodeZoom(factor));
        }
    }

    /// <summary>
    /// Brings xlide.exe's window to the front. Windows lets a process take the foreground only
    /// when the process that has it says so, and the click that asked for this landed in Excel,
    /// so Excel says so first.
    /// </summary>
    public void Raise()
    {
        Win32.AllowSetForegroundWindow(ClientProcessId);
        Send(PageFrames.Encode(PageFrames.Raise));
    }

    /// <summary>Says who this end is: the add-in, its protocol, and which Office it is in.</summary>
    public void PostHello() => Send(PageFrames.EncodeHello("addin", PagePipeServer.HostDisplayName));

    /// <summary>Tells xlide.exe something it should show the developer in words.</summary>
    public void Notice(string text) => Send(PageFrames.EncodeNotice(text));

    /// <summary>A page message off the pipe, on the host thread.</summary>
    public void DeliverPage(string json)
    {
        if (IsDisposed)
        {
            return;
        }

        WebView2Surface.MessageTap.Record(DebugName, "toHost", json);
        MessageReceived?.Invoke(json);
    }

    /// <summary>A claimed key off the pipe, on the host thread.</summary>
    public void DeliverKey(uint virtualKey, bool shift, bool control)
    {
        if (!IsDisposed)
        {
            KeyPressed?.Invoke(virtualKey, shift, control);
        }
    }

    private void Send(byte[] frame)
    {
        if (!IsDisposed)
        {
            _writer.Send(frame);
        }
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0)
        {
            return;
        }

        MessageReceived = null;
        KeyPressed = null;
        _writer.Dispose();

        try
        {
            // Closing the pipe is what tells xlide.exe the session is over, and what ends the
            // server's read loop on this connection.
            _pipe.Dispose();
        }
        catch (Exception ex) when (ex is IOException or ObjectDisposedException)
        {
            Log.Verbose($"standalone: closing the pipe: {ex.Message}");
        }
    }
}
