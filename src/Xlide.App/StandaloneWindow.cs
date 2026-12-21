using System.Collections.Concurrent;
using System.IO.Pipes;
using Xlide.Vbe.Core.Standalone;
using System.Runtime.InteropServices;
using System.Text.Json;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Standalone;
using Xlide.Vbe.Shim.WebView;

namespace Xlide.App;

/// <summary>
/// xlide's own window: the editor page in a browser, connected over a pipe to the add-in in one
/// Office session (docs/standalone-window.md).
///
/// This window decides nothing about the editor. The page talks in messages and the add-in
/// answers them, exactly as when the page sat in the editor's frame; this side only carries
/// them. Three things are its own: when to (re)load the page (when the add-in says load), which
/// keys belong to the editor rather than the page (the same tables the add-in uses, so no key
/// waits on a round trip into a host that may be stopped at a breakpoint), and its own size.
///
/// THREADS. The pipe is read on a thread of its own, which only parses and queues; every frame
/// is acted on here, on the window's thread, which owns the browser. Writing has its own thread
/// too (FrameWriter), so a busy Office never stalls typing here.
/// </summary>
internal sealed unsafe class StandaloneWindow : IDisposable
{
    private const string ClassName = "XlideStandaloneWindow";

    /// <summary>Posted by the reader thread: frames are waiting in the inbox.</summary>
    private const uint WmInbox = Win32.WmApp + 7;

    private const uint Ground = 0x001E1E1E;
    private const uint Foreground = 0x00CCCCCC;
    private const uint Dimmed = 0x00909090;

    private static bool _classRegistered;

    private readonly OfficeSession _session;
    private readonly NamedPipeClientStream _pipe;
    private readonly FrameWriter _writer;

    /// <summary>Frames from the add-in, parsed; a null entry means the pipe closed.</summary>
    private readonly ConcurrentQueue<JsonDocument?> _inbox = new();

    private nint _handle;
    private GCHandle _self;
    private WebView2Surface? _browser;
    private bool _revealed;
    private double _zoom = 1;
    private string _status;
    private string? _notice;
    private bool _disposed;

    private StandaloneWindow(OfficeSession session, NamedPipeClientStream pipe)
    {
        _session = session;
        _pipe = pipe;
        _status = $"Connecting to {session.Application}…";
        _writer = new FrameWriter(pipe, "xlide.exe pipe writer", reason =>
            Log.Info($"xlide.exe: writing to {session.Application} stopped ({reason?.Message ?? "closed"})"));
    }

    /// <summary>Opens the window and starts talking to the session. Null when the window could not be made.</summary>
    public static StandaloneWindow? Open(OfficeSession session, NamedPipeClientStream pipe)
    {
        if (!EnsureClassRegistered())
        {
            return null;
        }

        var window = new StandaloneWindow(session, pipe);
        window._self = GCHandle.Alloc(window);

        var handle = Win32.CreateWindowEx(
            0,
            ClassName,
            Title(session),
            Win32.WsOverlappedWindow | Win32.WsClipChildren,
            AppNative.CwUseDefault,
            AppNative.CwUseDefault,
            AppNative.CwUseDefault,
            AppNative.CwUseDefault,
            0,
            0,
            ShimModule.Handle,
            GCHandle.ToIntPtr(window._self));

        if (handle == 0)
        {
            Log.Error($"xlide.exe: the window could not be created, error {Marshal.GetLastWin32Error()}");
            window._self.Free();
            return null;
        }

        window._handle = handle;

        // The page is dark until told otherwise, and a white caption over it reads as a fault.
        Win32.DwmSetWindowAttribute(handle, AppNative.DwmUseImmersiveDarkMode, 1, sizeof(int));
        window.AdoptIcon();
        Win32.ShowWindow(handle, AppNative.SwShowNormal);

        // To the front: the person just pressed xlide's button. Excel, which had the foreground,
        // allowed this process to take it (StartXlideWindow); showing a window alone does not.
        Win32.SetForegroundWindow(handle);

        new Thread(window.ReadFrames) { IsBackground = true, Name = "xlide.exe pipe reader" }.Start();
        window._writer.Send(PageFrames.EncodeHello("window"));
        return window;
    }

    private static string Title(OfficeSession session) => $"xlide — {session.Application}";

    private void AdoptIcon()
    {
        if (ShimModule.SharedDirectory is not { } directory)
        {
            return;
        }

        var path = Path.Combine(directory, "xlide.ico");
        var big = AppNative.LoadImage(0, path, AppNative.ImageIcon, 0, 0, AppNative.LrLoadFromFile | AppNative.LrDefaultSize);
        var small = AppNative.LoadImage(0, path, AppNative.ImageIcon, 16, 16, AppNative.LrLoadFromFile);
        if (big != 0)
        {
            Win32.SendMessage(_handle, Win32.WmSetIcon, Win32.IconBig, big);
        }

        if (small != 0)
        {
            Win32.SendMessage(_handle, Win32.WmSetIcon, Win32.IconSmall, small);
        }
    }

    /// <summary>The reader thread: parse, queue, nudge the window. Nothing else.</summary>
    private void ReadFrames()
    {
        var reader = new FrameReader(_pipe);
        try
        {
            while (true)
            {
                var frame = reader.Next();
                _inbox.Enqueue(frame);
                if (!Win32.PostMessage(_handle, WmInbox, 0, 0))
                {
                    Log.Warn($"xlide.exe: could not post to the window, error {Marshal.GetLastWin32Error()}");
                }

                if (frame is null)
                {
                    return;
                }
            }
        }
        catch (Exception ex) when (ex is IOException or ObjectDisposedException or JsonException or InvalidDataException)
        {
            Log.Info($"xlide.exe: the pipe closed ({ex.GetType().Name}: {ex.Message})");
            _inbox.Enqueue(null);
            Win32.PostMessage(_handle, WmInbox, 0, 0);
        }
    }

    private void DrainInbox()
    {
        while (_inbox.TryDequeue(out var frame))
        {
            if (frame is null)
            {
                OnSessionGone();
                return;
            }

            using (frame)
            {
                try
                {
                    Handle(frame.RootElement);
                }
                catch (Exception ex)
                {
                    Log.Error("xlide.exe: a frame could not be handled", ex);
                }
            }
        }
    }

    private void Handle(JsonElement frame)
    {
        if (!frame.TryGetProperty("k", out var kind) || kind.ValueKind != JsonValueKind.String)
        {
            return;
        }

        if (kind.GetString() != PageFrames.Page)
        {
            Log.Info($"xlide.exe: frame '{kind.GetString()}'");
        }

        switch (kind.GetString())
        {
            case PageFrames.Hello:
                Log.Info($"xlide.exe: connected to {_session.Application} (process {_session.ProcessId})");
                SetStatus($"Waiting for {_session.Application} to send the editor…");
                break;

            case PageFrames.Load:
                LoadPage();
                break;

            case PageFrames.Page:
                if (frame.TryGetProperty("d", out var data) && data.ValueKind == JsonValueKind.String)
                {
                    _browser?.PostMessage(data.GetString()!);
                }

                break;

            case PageFrames.Reveal:
                _browser?.Reveal();
                _revealed = true;
                Win32.InvalidateRect(_handle, null, false);
                break;

            case PageFrames.Focus:
                // Only within this window. The add-in asks for focus whenever the editor would
                // have taken it back from a native pane; that must not pull this window in front
                // of whatever the developer is doing in Office.
                if (AppNative.GetForegroundWindow() == _handle)
                {
                    _browser?.Focus();
                }

                break;

            case PageFrames.Zoom:
                if (frame.TryGetProperty("f", out var factor) && factor.TryGetDouble(out var zoom))
                {
                    _zoom = zoom;
                    _browser?.SetZoomFactor(zoom);
                }

                break;

            case PageFrames.Raise:
                if (Win32.IsIconic(_handle))
                {
                    Win32.ShowWindow(_handle, AppNative.SwRestore);
                }

                Win32.SetForegroundWindow(_handle);
                break;

            case PageFrames.Notice:
                if (frame.TryGetProperty("text", out var text) && text.ValueKind == JsonValueKind.String)
                {
                    _notice = text.GetString();
                    SetStatus(_notice ?? string.Empty);
                }

                break;
        }
    }

    /// <summary>
    /// Starts the page afresh. The add-in asks for this whenever a surface takes this window, so
    /// the page says ready to that surface and is given everything again.
    /// </summary>
    private void LoadPage()
    {
        _browser?.Dispose();
        _browser = null;
        _revealed = false;
        SetStatus("Starting the editor…");

        _browser = WebView2Surface.Start(_handle, ClientBounds());
        if (_browser is null)
        {
            SetStatus("The editor could not start. xlide needs the Microsoft Edge WebView2 Runtime, "
                + "which Windows 11 includes; the log in %LOCALAPPDATA%\\xlide has the details.");
            return;
        }

        _browser.DebugName = "standalone";
        _browser.MessageReceived = json =>
        {
            // "Show in Excel" asks Office to come to the front, and Windows lets only the process
            // the person is using hand that over: this one, while they click in it. So for that
            // request this window passes its right to Office's process before forwarding. The
            // folder choosers are the same case: Office shows them, and without the right they
            // open behind this window (Add Folder... under Office Scripts; the sync dialog's
            // Choose folder).
            if (json.Contains("\"python.show\"", StringComparison.Ordinal)
                || json.Contains("\"scripts.addFolder\"", StringComparison.Ordinal)
                || json.Contains("\"action\":\"browse\"", StringComparison.Ordinal))
            {
                Win32.AllowSetForegroundWindow((uint)_session.ProcessId);
            }

            _writer.Send(PageFrames.EncodePage(json));
        };
        _browser.AcceleratorPressed = OnKey;
        _browser.SetZoomFactor(_zoom);
    }

    /// <summary>
    /// Claims the editor's own keys - F5, F8, F9, Ctrl+S, Ctrl+G and the rest - and sends them to
    /// the add-in, which runs them as it would for the page in the editor's frame. Decided here,
    /// from the add-in's own tables, because the browser needs an answer now and the add-in's
    /// thread may be stopped at a breakpoint.
    /// </summary>
    private bool OnKey(uint virtualKey)
    {
        // AltGr arrives as Ctrl+Alt; never take it for a Ctrl command.
        if ((Win32.GetKeyState(0x12 /* VK_MENU */) & Win32.KeyDownMask) != 0)
        {
            return false;
        }

        var shift = (Win32.GetKeyState(Win32.VkShift) & Win32.KeyDownMask) != 0;
        var control = (Win32.GetKeyState(Win32.VkControl) & Win32.KeyDownMask) != 0;
        if (VbeCommands.SurfaceCommandForKey(virtualKey, shift, control) is null
            && VbeCommands.ForKey(virtualKey, shift, control) == 0)
        {
            return false;
        }

        _writer.Send(PageFrames.EncodeKey(virtualKey, shift, control));
        return true;
    }

    /// <summary>
    /// The session ended: Office closed, or the add-in let go. Anything it said first is shown;
    /// an ordinary close of Office closes this window without a word.
    /// </summary>
    private void OnSessionGone()
    {
        Log.Info($"xlide.exe: {_session.Application} session ended");
        if (_notice is { } notice)
        {
            AppNative.MessageBox(_handle, notice, "xlide", AppNative.MbOk | AppNative.MbIconInformation);
        }

        Win32.DestroyWindow(_handle);
    }

    private void SetStatus(string status)
    {
        _status = status;
        Win32.InvalidateRect(_handle, null, false);
    }

    private PixelRect ClientBounds()
    {
        Rect rect;
        return Win32.GetClientRect(_handle, &rect)
            ? new PixelRect(0, 0, rect.Right - rect.Left, rect.Bottom - rect.Top)
            : default;
    }

    private static bool EnsureClassRegistered()
    {
        if (_classRegistered)
        {
            return true;
        }

        fixed (char* name = ClassName)
        {
            var windowClass = new WndClassExW
            {
                Size = (uint)sizeof(WndClassExW),
                Style = Win32.CsHRedraw | Win32.CsVRedraw,
                WindowProc = (nint)(delegate* unmanaged<nint, uint, nint, nint, nint>)&WindowProc,
                Instance = ShimModule.Handle,
                Cursor = Win32.LoadCursor(0, Win32.IdcArrow),
                ClassName = name,
            };

            if (Win32.RegisterClassEx(&windowClass) == 0 && Marshal.GetLastWin32Error() != Win32.ErrorClassAlreadyExists)
            {
                Log.Error($"xlide.exe: the window class could not be registered, error {Marshal.GetLastWin32Error()}");
                return false;
            }
        }

        _classRegistered = true;
        return true;
    }

    [UnmanagedCallersOnly]
    private static nint WindowProc(nint window, uint message, nint wParam, nint lParam)
    {
        try
        {
            if (message == Win32.WmNcCreate)
            {
                var create = (CreateStructW*)lParam;
                Win32.SetWindowLongPtr(window, Win32.GwlpUserData, create->CreateParams);
                return Win32.DefWindowProc(window, message, wParam, lParam);
            }

            var self = FromHandle(window);
            if (self is not null)
            {
                switch (message)
                {
                    case WmInbox:
                        self.DrainInbox();
                        return 0;

                    case Win32.WmSize:
                        self._browser?.SetBounds(self.ClientBounds());
                        return 0;

                    case AppNative.WmSetFocus:
                        self._browser?.Focus();
                        return 0;

                    case AppNative.WmDpiChanged:
                    {
                        var suggested = (Rect*)lParam;
                        Win32.SetWindowPos(window, 0, suggested->Left, suggested->Top,
                            suggested->Right - suggested->Left, suggested->Bottom - suggested->Top,
                            Win32.SwpNoZOrder | Win32.SwpNoActivate);
                        return 0;
                    }

                    case Win32.WmPaint:
                        self.Paint(window);
                        return 0;

                    case Win32.WmEraseBackground:
                        return 1;

                    case AppNative.WmDestroy:
                        self.Dispose();
                        AppNative.PostQuitMessage(0);
                        return 0;
                }
            }

            if (message == Win32.WmNcDestroy)
            {
                var stored = Win32.GetWindowLongPtr(window, Win32.GwlpUserData);
                if (stored != 0)
                {
                    Win32.SetWindowLongPtr(window, Win32.GwlpUserData, 0);
                    var handle = GCHandle.FromIntPtr(stored);
                    if (handle.IsAllocated)
                    {
                        handle.Free();
                    }
                }
            }
        }
        catch (Exception ex)
        {
            // Nothing may escape into the window procedure.
            Log.Error($"xlide.exe: WndProc failed for message 0x{message:X}", ex);
        }

        return Win32.DefWindowProc(window, message, wParam, lParam);
    }

    private static StandaloneWindow? FromHandle(nint window)
    {
        var stored = Win32.GetWindowLongPtr(window, Win32.GwlpUserData);
        if (stored == 0)
        {
            return null;
        }

        var handle = GCHandle.FromIntPtr(stored);
        return handle.IsAllocated ? handle.Target as StandaloneWindow : null;
    }

    /// <summary>
    /// What shows until the page is up, and whenever it is not: the ground, the wordmark, and a
    /// line saying what is happening. Explanatory text, so it is not cut short: it is drawn
    /// across the window's width and wraps.
    /// </summary>
    private void Paint(nint window)
    {
        PaintStruct paint;
        var dc = Win32.BeginPaint(window, &paint);
        if (dc == 0)
        {
            return;
        }

        try
        {
            if (_revealed && _browser is not null)
            {
                // The browser owns every pixel it covers; the fringe of a resize gets the ground.
                FillGround(dc, paint.Paint);
                return;
            }

            Rect client;
            if (!Win32.GetClientRect(window, &client))
            {
                return;
            }

            FillGround(dc, client);
            _ = Win32.SetBkMode(dc, Win32.BackgroundTransparent);
            var centerY = (client.Top + client.Bottom) / 2;

            var wordmark = client;
            wordmark.Bottom = centerY - 8;
            DrawText(dc, "xlide", wordmark, -30, Win32.FontWeightSemibold, Foreground,
                Win32.DtCenter | Win32.DtVCenter | Win32.DtSingleLine | Win32.DtNoPrefix);

            var line = client;
            line.Top = centerY + 8;
            line.Left += 48;
            line.Right -= 48;
            DrawText(dc, _status, line, -15, 400, Dimmed, Win32.DtCenter | DtWordBreak | Win32.DtNoPrefix);
        }
        finally
        {
            Win32.EndPaint(window, &paint);
        }
    }

    private const uint DtWordBreak = 0x0010;

    private static void FillGround(nint dc, Rect rect)
    {
        var brush = Win32.CreateSolidBrush(Ground);
        if (brush != 0)
        {
            _ = Win32.FillRect(dc, &rect, brush);
            Win32.DeleteObject(brush);
        }
    }

    private static void DrawText(nint dc, string text, Rect rect, int height, int weight, uint colour, uint format)
    {
        var font = Win32.CreateFont(height, 0, 0, 0, weight, 0, 0, 0, Win32.FontDefaultCharset, 0, 0,
            Win32.FontClearTypeQuality, 0, "Segoe UI");
        if (font == 0)
        {
            return;
        }

        var previous = Win32.SelectObject(dc, font);
        _ = Win32.SetTextColor(dc, colour);
        Win32.DrawText(dc, text, -1, &rect, format);
        Win32.SelectObject(dc, previous);
        Win32.DeleteObject(font);
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        _browser?.Dispose();
        _browser = null;

        // The writer drains what is queued - the last keystrokes included - before the pipe
        // closes, and closing it is what tells the add-in this window is gone.
        _writer.Dispose();
        _pipe.Dispose();
        while (_inbox.TryDequeue(out var frame))
        {
            frame?.Dispose();
        }
    }
}
