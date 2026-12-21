using System.Diagnostics;
using System.Globalization;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Standalone;

namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// The editor in its own window: xlide.exe connects to this session over a pipe and shows the
/// page there instead of over the editor's frame (docs/standalone-window.md).
///
/// Everything else stays where it was. This session keeps driving the object model, the
/// debugger and the ghost palettes on the host thread exactly as before; only the page moved,
/// and the page only ever spoke in messages.
/// </summary>
internal sealed partial class AddInSession
{
    private PagePipeServer? _pagePipe;

    /// <summary>
    /// True when the editor's own windows are left exactly as Office made them and xlide shows
    /// only in xlide.exe (settings: editor.window, default "standalone"). Taken once, when the
    /// session reads its settings.
    /// </summary>
    private bool _handsOff;

    /// <summary>
    /// The page in xlide.exe's window while one is connected. The session owns it, not the
    /// surface: a surface rebuilt over a new frame takes the same page back.
    /// </summary>
    private RemotePage? _remotePage;

    /// <summary>Whether xlide.exe's window is showing the page: the workspace watch runs for it.</summary>
    private bool StandalonePageConnected => _remotePage is { IsDisposed: false };

    private void StartStandalonePipe()
    {
        _pagePipe ??= PagePipeServer.Start(
            Interop.ShimModule.SharedDirectory,
            // Off the host thread: the surface's marshal queue is the one way onto it. No surface
            // means no editor yet, and the server tells xlide.exe so.
            action => _editorSurface?.RunOnHostThread(action) ?? false,
            OnStandaloneConnected,
            OnStandaloneDisconnected);
    }

    private void OnStandaloneConnected(RemotePage page)
    {
        if (_stopped || _editorSurface is null)
        {
            page.Notice("This Office session is closing.");
            page.Dispose();
            return;
        }

        if (_remotePage is { } previous && !ReferenceEquals(previous, page))
        {
            // The pipe has one instance, so this is a window that went away without the read
            // loop noticing yet. The new one wins.
            _editorSurface.DetachRemote(previous);
            previous.Dispose();
        }

        _remotePage = page;
        AttachStandalonePage(_editorSurface);
        RefreshSurfacePlacement();

        // Placement re-decides polling only when the editor's frame changes, and opening from
        // the ribbon leaves it hidden: the watch for workbooks opened later starts here.
        UpdatePolling();

        // The window the ribbon button just started: brought to the front once it is connected,
        // in case it came up behind Excel (a slow first start, or Excel taking the focus back
        // when the ribbon's click finished).
        if (_raiseOnConnect && Environment.TickCount64 - _xlideStartedAt < 30_000)
        {
            Log.Info("standalone: xlide.exe connected after the ribbon started it; bringing it forward");
            page.Raise();
        }

        _raiseOnConnect = false;
    }

    private void OnStandaloneDisconnected(RemotePage page)
    {
        if (ReferenceEquals(_remotePage, page))
        {
            _remotePage = null;
        }

        _editorSurface?.DetachRemote(page);
        page.Dispose();
        RefreshSurfacePlacement();
        UpdatePolling();
    }

    /// <summary>
    /// Hands the connected page to <paramref name="surface"/> and tells xlide.exe to load it
    /// afresh. Fresh every time, because a surface knows nothing of what a page it never talked
    /// to already holds: the load makes the page say ready, and ready is what makes the surface
    /// re-open every document and the session re-say every state.
    /// </summary>
    private void AttachStandalonePage(Editor.EditorSurface surface)
    {
        if (_remotePage is not { IsDisposed: false } page)
        {
            return;
        }

        surface.AttachRemote(page);
        page.Load();
        page.SetZoomFactor(_settings.UiScale);
    }

    private void RaiseStandaloneWindow()
    {
        if (_remotePage is { IsDisposed: false } page)
        {
            Log.Info("standalone: the editor's frame was clicked; bringing xlide.exe forward");
            page.Raise();
        }
    }

    /// <summary>xlide.exe as this session last started it, so a second click does not start another.</summary>
    private Process? _xlideProcess;
    private long _xlideStartedAt;

    /// <summary>Set when the ribbon starts xlide.exe: its window comes to the front when it connects.</summary>
    private bool _raiseOnConnect;

    /// <summary>Whether the ribbon button can be answered now: the surface is the way onto this thread.</summary>
    internal bool IsReadyForRibbon => !_stopped && _editorSurface is not null;

    /// <summary>Answers a ribbon click that waited for this session to come up (RibbonOpen).</summary>
    internal void TakeRibbonOpen()
    {
        if (!IsReadyForRibbon)
        {
            return;
        }

        if (RibbonOpen.TryTake(out var hideEditor))
        {
            OpenFromRibbon(hideEditor);
        }
    }

    /// <summary>
    /// The ribbon's xlide button: xlide.exe started for this Office, or brought forward when it is
    /// already connected. Drawn over the VBE instead (editor.window), xlide is the VBE's window,
    /// so that is shown.
    /// </summary>
    internal void OpenFromRibbon(bool hideEditor)
    {
        if (!_handsOff)
        {
            SetEditorWindowVisible(true);
            return;
        }

        if (_remotePage is { IsDisposed: false } page)
        {
            page.Raise();
        }
        else
        {
            StartXlideWindow();
        }

        if (hideEditor)
        {
            SetEditorWindowVisible(false);
        }
    }

    /// <summary>The VBE's window, shown only to bring the VBE up for the ribbon, closed again.</summary>
    internal void HideEditorWindowAfterRibbon()
    {
        if (_handsOff && _remotePage is null)
        {
            SetEditorWindowVisible(false);
        }
    }

    private void SetEditorWindowVisible(bool visible)
    {
        try
        {
            using var main = _editor.GetObject("MainWindow");
            main?.SetBool("Visible", visible);
        }
        catch (Exception ex)
        {
            Log.Info($"ribbon: the editor's window could not be {(visible ? "shown" : "hidden")} ({ex.GetType().Name})");
        }
    }

    private void StartXlideWindow()
    {
        if (_xlideProcess is { HasExited: false } && Environment.TickCount64 - _xlideStartedAt < 30_000)
        {
            Log.Info("ribbon: xlide.exe is still starting");
            return;
        }

        var directory = Interop.ShimModule.SharedDirectory;
        var exe = directory is null ? null : Path.Combine(directory, "xlide.exe");
        if (exe is null || !File.Exists(exe))
        {
            Log.Warn($"ribbon: no xlide.exe beside the add-in ({exe ?? "no folder"})");
            return;
        }

        try
        {
            var info = new ProcessStartInfo(exe) { UseShellExecute = false, WorkingDirectory = directory };
            info.ArgumentList.Add("--pid");
            info.ArgumentList.Add(Environment.ProcessId.ToString(CultureInfo.InvariantCulture));
            _xlideProcess?.Dispose();
            _xlideProcess = Process.Start(info);
            _xlideStartedAt = Environment.TickCount64;

            // Windows lets a process take the foreground only when the one that has it says so.
            // The click landed in Excel, so Excel says so for the window it is starting; without
            // this, xlide.exe opened behind Excel's main window.
            if (_xlideProcess is { } started)
            {
                Win32.AllowSetForegroundWindow((uint)started.Id);
                _raiseOnConnect = true;
            }
            Log.Info($"ribbon: started xlide.exe (process {_xlideProcess?.Id})");
        }
        catch (Exception ex)
        {
            Log.Error("ribbon: xlide.exe could not be started", ex);
        }
    }

    private void StopStandalone()
    {
        _xlideProcess?.Dispose();
        _xlideProcess = null;

        // Not detached from the surface: the surface is coming down too, and detaching would
        // start a browser in the frame only to close it again.
        if (_remotePage is { } page)
        {
            _remotePage = null;

            // No notice: Office closing is ordinary, and xlide.exe closes with it in silence.
            page.Dispose();
        }

        _pagePipe?.Dispose();
        _pagePipe = null;
    }
}
