using System.Runtime.InteropServices;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>One code pane window the editor is currently showing.</summary>
/// <param name="Window">Handle of the pane window.</param>
/// <param name="Component">Component the pane is showing, or null when it could not be matched.</param>
/// <param name="Bounds">Screen rectangle of the pane.</param>
/// <param name="IsVisible">Whether the pane is currently shown.</param>
/// <param name="Project">
/// Identity of the project the component belongs to, or null when it could not be told apart -
/// a caption names only the component, so when two projects share the component's name the
/// pane's owner is ambiguous from here.
/// </param>
internal readonly record struct CodePane(
    nint Window,
    string? Component,
    PixelRect Bounds,
    bool IsVisible,
    string? Project = null
);

/// <summary>A component that has a pane open, with the identity of the project that owns it.</summary>
internal readonly record struct OpenComponent(string Name, string? Project, string? ProjectName = null);

/// <summary>
/// Keeps an up to date picture of which code panes exist, where they are, and what they show.
///
/// This is the map an editor surface is positioned by, so it has to be correct rather than
/// approximately correct. Two sources are combined because neither is sufficient alone. Window
/// enumeration finds the pane windows and their rectangles, which the object model does not expose.
/// The object model lists which components actually have panes open, which the windows cannot say
/// reliably, because a pane window shares its class with the Immediate window and its caption is
/// localised.
///
/// Everything here runs on the host user interface thread.
/// </summary>
internal sealed class CodePaneTracker : IDisposable
{
    /// <summary>Window class the editor uses for code panes, and for the Immediate window.</summary>
    internal const string PaneClass = "VbaWindow";

    /// <summary>Window class of the editor's own frame.</summary>
    internal const string FrameClass = "wndclass_desked_gsk";
    private readonly DispatchObject _editor;
    private readonly List<CodePane> _panes = [];
    private readonly List<nint> _candidates = [];
    private WindowEventHook? _hook;
    private bool _refreshing;

    /// <summary>
    /// Component names the editor last reported as having a pane open.
    ///
    /// Reading this costs several calls into the object model, and a single splitter drag raises a
    /// location change for every affected window on every mouse move. Re-reading it per event would
    /// turn one gesture into hundreds of cross-process calls on the thread the user is typing on.
    /// It changes only when a pane opens or closes, so it is cached and invalidated by exactly
    /// those events.
    /// </summary>
    private (List<OpenComponent> Components, string[] Names)? _openComponents;

    public CodePaneTracker(DispatchObject editor) => _editor = editor;

    /// <summary>Panes as of the last refresh.</summary>
    public IReadOnlyList<CodePane> Panes => _panes;

    /// <summary>Raised after the set of panes, or any pane's position, has changed.</summary>
    public event Action<IReadOnlyList<CodePane>>? Changed;

    /// <summary>
    /// Raised when a refresh could not be completed because the editor is not answering, which
    /// happens while it runs the developer's code. Whoever owns a timer should keep one running
    /// and retry, because the window events that normally drive refreshes stop mattering the
    /// moment they all fail, and the picture stays wrong until something asks again.
    /// </summary>
    public event Action? RefreshFailed;

    /// <summary>True while the picture is known to be out of date because refreshes are failing,
    /// or because a burst of events outran the trailing passes and its tail was dropped.</summary>
    public bool Stale => _failedRefreshes > 0 || _refreshDropped;

    /// <summary>Set when a burst outran the trailing passes; the poll's retry clears it.</summary>
    private bool _refreshDropped;

    /// <summary>Consecutive refreshes the editor has refused, for recovery and log discipline.</summary>
    private int _failedRefreshes;

    /// <summary>
    /// Whether the window hook should automatically hide the native VBE Toolbox floating window.
    /// Disabled while the developer has switched to native VBE mode (#591) and during shutdown
    /// layout restoration so native UserForm designing works normally.
    /// </summary>
    public bool SuppressToolbox { get; set; } = true;

    /// <summary>
    /// Hides any visible native Office tool-window MiniFrames (such as the UserForm Toolbox)
    /// owned by this process. Called at startup and when returning from native VBE mode.
    /// </summary>
    public static void HideVisibleMiniFrames(string reason = "toolbox")
    {
        foreach (var standing in VisibleMiniFrames())
        {
            Log.Info($"code panes: putting the {reason} toolbox down {standing:X}");
            Win32.ShowWindow(standing, 0);
            NativeToolbox.NotePutDown();
        }
    }

    public void Start()
    {
        _hook = WindowEventHook.Install(OnWindowEvent);

        // A Toolbox shown BEFORE the hook armed fires no event this session will ever hear:
        // a workbook saved with designer state restores it during load, and a host that
        // loads the add-in late leaves that show in the past. One Win32 sweep at arm time
        // closes the gap - the object model's Visible cannot, for this species (measured
        // 2026-08-14: route-end OM sweeps ran dozens of times while a restored Toolbox
        // stood).
        if (SuppressToolbox)
        {
            HideVisibleMiniFrames("boot");
        }

        Refresh();
    }

    /// <summary>
    /// Raised on any window destruction in the process. A dying pane cannot be told from a
    /// dying tooltip here - destruction strips a window of its class name before the event
    /// arrives - so the listener treats every destroy as "a pane may have closed" and
    /// re-derives cheaply for a moment. The need: the tracker only ever holds the pane
    /// windows it can match, the active one in practice, so a HIDDEN pane's close changes
    /// nothing in its picture and Changed stays silent while the strip shows a dead tab.
    /// </summary>
    public Action? WindowDestroyed { get; set; }

    /// <summary>
    /// Raised when a window in this process APPEARED or WENT - the rare events, the ones a full
    /// pane refresh already rides. The session uses it to ask whether the native designer changed
    /// a form behind the product's back: a native design session is bracketed by these, because
    /// raising the designer window is a show and closing it is a hide or a destroy.
    /// </summary>
    public Action? SurfaceStirred { get; set; }

    /// <summary>
    /// Raised when the editor's own frame or its document area moves or resizes.
    ///
    /// This is a different fact from <see cref="Changed"/>, and the difference bit: Changed
    /// fires only when the PANE list differs, so an editor with no visible pane - the empty
    /// workspace - resized in silence, and the surface sat at its old size while the window
    /// grew around it (the developer's report, 2026-08-04). The frame's own window events are
    /// the one signal that exists in every state.
    /// </summary>
    public Action? FrameChanged { get; set; }

    /// <summary>
    /// Raised when a top-level window of the host process becomes the foreground window: the
    /// developer came back to the editor, or the host brought it forward.
    ///
    /// The one cue there is that a module may have been written from the host's side while its
    /// pane stayed active. Access adds an event handler to a form's module and then points at
    /// that module; when its pane is already the active one, no pane is created, shown, moved
    /// or renamed, so nothing above this fires (#254, measured: not one window event). Carries
    /// the window, because the host's own frame coming forward is the other half of the story:
    /// the developer leaving the editor for the host.
    /// </summary>
    public Action<nint>? CameForward { get; set; }

    /// <summary>
    /// Raised when a window in the host process receives Win32 keyboard focus. Used to reclaim
    /// keyboard focus immediately when VBE7 focuses a covered native <c>VbaWindow</c> (for
    /// example on hitting <c>Stop</c>, a breakpoint, or closing a native modal dialog).
    /// </summary>
    public Action<nint>? FocusMoved { get; set; }

    /// <summary>
    /// A window was renamed, with its handle. The editor renames its own main window as the active
    /// project and module change, which is the only notice anything holding that title bar gets.
    /// </summary>
    public Action<nint>? CaptionChanged { get; set; }

    /// <summary>
    /// The editor's main window in this process, or zero before it exists. Found by class and
    /// filtered by process, because the class is not unique to us: a second host running the same
    /// editor has one too, and dressing someone else's window would be a bug nobody could explain.
    /// </summary>
    public static nint MainWindow()
    {
        var ours = Win32.GetCurrentProcessId();

        nint frame = 0;

        while ((frame = Win32.FindWindowEx(0, frame, FrameClass, null)) != 0)
        {
            Win32.GetWindowThreadProcessId(frame, out var owner);

            if (owner == ours)
            {
                return frame;
            }
        }

        return 0;
    }

    /// <summary>One class the editor's floating palettes wear.</summary>
    private const string FloatingPaletteClass = "VBFloatingPalette";

    /// <summary>
    /// The OTHER class a palette wears: the Office tool-window frame, "F3 MinFrame" plus a
    /// per-process hex suffix, so it is matched by prefix. The Toolbox restored by a
    /// workbook saved with designer state shows as THIS species at session boot (measured
    /// 2026-08-14, the owner's fourth report: the standing window's class, read from
    /// outside, was "F3 MinFrame 8a860000" - and every defense before this one, plus the
    /// verification enums that declared them working, filtered on VBFloatingPalette).
    /// </summary>
    private const string MiniFramePrefix = "F3 MinFrame";

    /// <summary>
    /// The Toolbox window's handle, resolved from the object model the first time a palette
    /// shows and re-resolved whenever a shown palette does not match it. Type 10 in the
    /// editor's window-type enumeration, matched by HANDLE because captions are localised.
    /// </summary>
    private nint _toolboxWindow;

    private bool IsTheToolbox(nint window) =>
        window != 0 && (window == _toolboxWindow || window == ResolveToolboxWindow());

    /*
     * The boot sweep's enumeration callback must be static and unmanaged, so its hits go
     * into a static list behind a gate - the dialog watch's own pattern. Collection is the
     * only thing done under the gate.
     */
    /// <summary>Every visible top-level MinFrame this process owns - native tool-window
    /// frames, none of which is ever this product's.</summary>
    private static unsafe nint[] VisibleMiniFrames()
    {
        var hits = new List<nint>();
        var gc = GCHandle.Alloc(hits);

        try
        {
            Win32.EnumWindows((nint)(delegate* unmanaged<nint, nint, int>)&OnTopLevelMiniFrame, GCHandle.ToIntPtr(gc));
            return [.. hits];
        }

        finally
        {
            gc.Free();
        }
    }

    [UnmanagedCallersOnly]
    private static int OnTopLevelMiniFrame(nint window, nint parameter)
    {
        try
        {
            if (parameter == 0 || GCHandle.FromIntPtr(parameter).Target is not List<nint> hits)
            {
                return 0;
            }

            Win32.GetWindowThreadProcessId(window, out var owner);

            if (
                owner == Win32.GetCurrentProcessId()
                && Win32.IsWindowVisible(window)
                && Win32
                    .ReadClassName(window)
                    .StartsWith(MiniFramePrefix, StringComparison.Ordinal)
            )
            {
                hits.Add(window);
            }

            return hits.Count < 32 ? 1 : 0;
        }

        catch
        {
            return 1;
        }
    }

    /// <summary>Reads the Toolbox's handle off the object model and remembers it. Zero when
    /// the editor will not answer - the next asker resolves again.</summary>
    private nint ResolveToolboxWindow()
    {
        if (_holds > 0)
        {
            return 0;
        }

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var candidate = windows!.GetItem(i);

                if (candidate?.GetInt32("Type") == 10)
                {
                    _toolboxWindow = (nint)(uint)candidate.GetInt32("HWnd");
                    return _toolboxWindow;
                }
            }
        }

        catch
        {
            // An editor that will not answer keeps its palette this once.
        }

        return 0;
    }

    private void OnWindowEvent(WindowEvent windowEvent)
    {
        // Its own fact, and nothing below is about it: no pane moved and none was made.
        if (windowEvent.IsForeground)
        {
            Log.Verbose($"window event: foreground {Win32.ReadClassName(windowEvent.Window)} {windowEvent.Window:X}");
            CameForward?.Invoke(windowEvent.Window);
            return;
        }

        if (windowEvent.IsFocus)
        {
            FocusMoved?.Invoke(windowEvent.Window);
            return;
        }

        // Ahead of the layout gate, which does not admit renames: the editor rewrites its own
        // caption whenever the active project or module changes, and that is exactly when anything
        // that has taken the title bar over has to take it over again.
        if (windowEvent.IsNameChange && !windowEvent.IsCaret)
        {
            CaptionChanged?.Invoke(windowEvent.Window);

            /*
             * A RENAMED COMPONENT KEEPS ITS PANE, so the cache below never hears about it.
             *
             * That cache holds the components with panes open and is invalidated when a pane
             * appears or disappears, on the reasoning that nothing else can change the set. A
             * rename changes what a component is CALLED without touching a window, and the names
             * are what a pane's caption is matched against: a stale one matches nothing, and an
             * unmatched pane is dropped rather than guessed at, which loses the tab.
             *
             * Measured before changing it, and it did not reproduce: renaming a module with its
             * pane shown, in the background, with references and without, all followed correctly,
             * because something else in the rename path happens to invalidate this. That is luck
             * to depend on, and the same shape of assumption cost a day elsewhere this week, so
             * the event that actually corresponds to the change now clears it.
             *
             * Only for the editor's own windows. The host rewrites its frame caption constantly,
             * and invalidating on every one of those would re-read the component list several
             * times a second to notice nothing.
             */
            if (IsEditorClass(Win32.ReadClassName(windowEvent.Window)))
            {
                _openComponents = null;
            }
        }

        if (!windowEvent.AffectsLayout || windowEvent.IsCaret)
        {
            return;
        }

        var className = Win32.ReadClassName(windowEvent.Window);

        // THE TOOLBOX NEVER SHOWS - the owner's rule, restated four times before every hole
        // was found (2026-08-13 twice, 2026-08-14 twice). It arrives on POSTED messages
        // after every synchronous put-down this product makes, and at SESSION BOOT when a
        // workbook saved with designer state restores it - so the put-down lives here, in
        // the event that showed it, for BOTH of its window species. An Office MinFrame (the
        // species the boot restore uses, which every earlier defense filtered out by class)
        // goes down UNCONDITIONALLY: every native tool window this product replaces wears
        // that frame and none of ours ever does, and the object model's Visible cannot even
        // touch it (measured 2026-08-14: route-end sweeps ran dozens of times while a
        // restored Toolbox stood). A VBFloatingPalette goes down only when it IS the
        // Toolbox, matched by HANDLE off the object model - Type 10, never the localised
        // caption - because the Watches and Locals ghosts share that class.
        if (
            DesignerRunGuard.ShouldSuppressNativeToolbox(nativeVbeMode: !SuppressToolbox)
            && windowEvent.IsShow
            && (className.StartsWith(MiniFramePrefix, StringComparison.Ordinal)
                || (className == FloatingPaletteClass && IsTheToolbox(windowEvent.Window)))
        )
        {
            Log.Info($"window event: putting the toolbox down {windowEvent.Window:X} ({className})");
            Win32.ShowWindow(windowEvent.Window, 0);
            NativeToolbox.NotePutDown();
        }

        // Track top-level runtime UserForm windows (ThunderDFrame without WS_CHILD) so that even
        // when a modeless form closes while VBProject.Mode is already Design, background Designer
        // probes stand down across VBE7's teardown window instead of racing WM_DESTROY (#563, #565).
        var isRuntimeFormEvent = false;

        if (
            string.Equals(className, "ThunderDFrame", StringComparison.Ordinal)
            && Diagnostics.DialogWatch.IsTopLevelRuntimeForm(windowEvent.Window)
            && Win32.IsWindowVisible(windowEvent.Window)
        )
        {
            _seenRuntimeForms.Add(windowEvent.Window);
            Diagnostics.DialogWatch.NoteRunningFormSeen();
            isRuntimeFormEvent = true;
        }

        else if ((windowEvent.IsHide || windowEvent.IsDestroy) && _seenRuntimeForms.Contains(windowEvent.Window))
        {
            Diagnostics.DialogWatch.NoteRunningFormSeen();
            isRuntimeFormEvent = true;
            _seenRuntimeForms.Remove(windowEvent.Window);
        }

        // Moves are logged only for the editor's own windows. The hook hears the whole
        // process, and resizing the HOST streams thousands of move events for its own
        // controls per second - a line each was most of the resize lag all by itself.
        // Appearing and disappearing stays logged for everything: those are rare and every
        // one of them is a story.
        if (!windowEvent.IsLocationChange || IsEditorClass(className))
        {
            Log.Verbose($"window event: {windowEvent.Describe()} {className} {windowEvent.Window:X}");
        }

        // A pane appearing or disappearing changes which components have panes open. So does a
        // rename, which is handled above where the name change arrives. Include pane show/hide
        // because VBE7 can fire EVENT_OBJECT_CREATE before registering a newly opened pane in
        // VBE.CodePanes (for example Access Build Event opening a Form module for the first time),
        // caching an empty or incomplete open-components list until the pane is shown (#686).
        if (
            windowEvent.IsCreate
            || windowEvent.IsDestroy
            || ((windowEvent.IsShow || windowEvent.IsHide) && className == PaneClass)
        )
        {
            _openComponents = null;
        }

        Diagnostics.PerfCounters.WindowEvent();

        // RECORDED, NOT ACTED ON, while this product is inside Remove or Import itself. The
        // events below are the editor tearing the component's own windows down, and a refresh
        // taken then reads the component list and the panes out of an editor mid-change. See
        // Hold for what that cost.
        if (_holds > 0)
        {
            if (!windowEvent.IsLocationChange || MovesPanes(className))
            {
                _heldRefresh = true;
            }

            if (className == FrameClass || className == "MDIClient")
            {
                _heldFrame = true;
            }

            if (windowEvent.IsDestroy)
            {
                _heldDestroy = true;
            }

            if (windowEvent.IsShow || windowEvent.IsHide || windowEvent.IsCreate || windowEvent.IsDestroy)
            {
                _heldStir = true;
            }

            return;
        }

        // A window MOVING somewhere else in the process is not news here.
        //
        // The hook hears everything the host owns, and resizing a frame moves every toolbar,
        // scrollbar and child control inside it. One drag of the editor's frame measured 1,298
        // window events for 60 size steps, and a full refresh ran for every one of them: 188ms
        // of that gesture, the largest single cost in it and three times what moving the surface
        // itself took (2026-08-06). What a refresh computes is pane rectangles and which panes
        // are open, and a window OUTSIDE the editor moving can change neither.
        //
        // Appearing and disappearing still refreshes for everything, whatever the class: those
        // are rare, and one of them is how a pane closing gets noticed at all.
        if (!windowEvent.IsLocationChange || MovesPanes(className))
        {
            Refresh();
        }

        // After the refresh, so a pane-driven placement (via Changed) has already happened and
        // the frame-driven one sees final rectangles.
        if (className == FrameClass || className == "MDIClient")
        {
            FrameChanged?.Invoke();
        }

        if (windowEvent.IsDestroy)
        {
            // NOT SHORTCUT FROM HERE, and it was tried. A destroy event names the pane's CHILD
            // windows rather than the pane, so matching one against a tracked pane never fired
            // once; what makes a close feel immediate is the fast resync poll the session runs
            // afterwards (see AddInSession.UpdatePolling, 2026-08-08).
            WindowDestroyed?.Invoke();
        }

        // A WINDOW APPEARING OR GOING is the cue for asking whether the native designer changed a
        // form behind this product's back. Those three events are the rare ones - the comment
        // above says so and a full pane refresh already rides them - and a native designer
        // session is BRACKETED by them: raising the window is a show, closing it a hide or a
        // destroy. Moves are not included, deliberately: a drag inside a form raises none (MSForms
        // draws its controls windowless) and a frame resize raises thousands.
        if (
            (windowEvent.IsShow || windowEvent.IsHide || windowEvent.IsCreate || windowEvent.IsDestroy)
            && !isRuntimeFormEvent
            && !IsForeignPopupClass(className)
        )
        {
            SurfaceStirred?.Invoke();
        }
    }

    private readonly HashSet<nint> _seenRuntimeForms = [];

    /// <summary>
    /// Host, WebView2/Chromium, tooltip, and IME popup classes that never represent a VBE
    /// designer or unlock dialog and therefore must not stir designer liveness walks.
    /// </summary>
    private static bool IsForeignPopupClass(string? className) =>
        className is { Length: > 0 }
            && (className.StartsWith("Chrome_", StringComparison.OrdinalIgnoreCase)
                || className.StartsWith("tooltips_", StringComparison.OrdinalIgnoreCase)
                || className.StartsWith("MSO_", StringComparison.OrdinalIgnoreCase)
                || className.StartsWith("NetUI", StringComparison.OrdinalIgnoreCase)
                || className.StartsWith("MSCTFIME", StringComparison.OrdinalIgnoreCase)
                || string.Equals(className, "IME", StringComparison.OrdinalIgnoreCase)
                || string.Equals(className, "Intermediate D3D Window", StringComparison.OrdinalIgnoreCase)
                || string.Equals(className, "XlideEditorOverlay", StringComparison.OrdinalIgnoreCase));

    /// <summary>The window classes whose movements concern the editor surface.</summary>
    private static bool IsEditorClass(string? className) =>
        className is FrameClass
            or "MDIClient"
            or PaneClass
            or "XlideEditorOverlay"
            or "MsoCommandBarDock"
            or "MsoCommandBar";

    /// <summary>
    /// Whether a window MOVING can have moved a code pane. Narrower than the editor's own
    /// windows, which is what deserves a log line rather than what deserves a refresh.
    ///
    /// A pane lives inside the MDI client, inside the frame. Those three moving can move a pane;
    /// nothing else in the editor can. Measured over one resize drag, 60 size steps produced 531
    /// of these events and only 236 came from the three (2026-08-06):
    ///
    /// - The toolbars, 236 of them, are half the traffic and move no pane. What they DO change is
    ///   how much room is left for the MDI client - and the MDI client says so itself, with its
    ///   own event, which is still heard.
    /// - Our own overlay, 59 of them, moved because we moved it a moment earlier. A refresh
    ///   caused by our own placement is a loop that tells us nothing.
    ///
    /// Appearing and disappearing is unaffected and still refreshes for every class, because a
    /// pane closing is exactly the thing that must never be missed.
    /// </summary>
    private static bool MovesPanes(string? className) => className is FrameClass or "MDIClient" or PaneClass;

    /// <summary>Set when events arrive while a refresh is running, so none of them are lost.</summary>
    private bool _refreshQueued;

    /// <summary>Holds outstanding, and what the hook heard while one was.</summary>
    private int _holds;
    private bool _heldRefresh;
    private bool _heldFrame;
    private bool _heldDestroy;
    private bool _heldStir;

    /// <summary>
    /// A hold on the tracker for as long as this product itself removes or imports a component.
    ///
    /// The hook hears the editor tear the component's windows down, and the hook runs on this
    /// thread WHILE the editor is still inside Remove or Import, because the editor pumps
    /// messages there. A refresh taken at that moment reads the component list and the panes
    /// out of an editor that is mid-change, and the surface then follows whatever pane is left,
    /// reading that module's text out of the same editor. On 2026-09-08, the day the machine's
    /// September Windows update landed, that was an access violation inside VBE7.DLL at three
    /// different offsets, five runs in five, on every build back to 0.14.2 - and Excel driven
    /// through the object model alone, with no add-in loaded, survived the same three
    /// operations three times over. Held, the hook records what it heard; the release replays
    /// it once, after the editor is consistent again. Nests.
    /// </summary>
    public IDisposable Hold()
    {
        _holds++;
        return new HoldToken(this);
    }

    /// <summary>
    /// Whether this product is inside a Remove or an Import of its own right now. The poll is a
    /// window timer, and a pump that delivers this hook's events can deliver a timer too, so
    /// anything that reads the component list from a tick asks this first, for the reason
    /// <see cref="Hold"/> gives.
    /// </summary>
    public bool IsHeld => _holds > 0;

    private void Release()
    {
        if (_holds == 0)
        {
            return;
        }

        if (--_holds > 0)
        {
            return;
        }

        var refresh = _heldRefresh;
        var frame = _heldFrame;
        var destroy = _heldDestroy;
        var stir = _heldStir;
        _heldRefresh = false;
        _heldFrame = false;
        _heldDestroy = false;
        _heldStir = false;

        // Said, so a held remove can be seen to have been held: the hold changes nothing visible
        // when it works, and a remove that skipped it looks exactly the same until it crashes.
        if (Log.VerboseEnabled)
        {
            if (refresh || frame || destroy || stir)
            {
                Log.Verbose(
                    $"code panes: hold released, replaying what it heard:{(refresh ? " refresh" : "")}{(frame ? " frame" : "")}{(destroy ? " destroy" : "")}{(stir ? " stir" : "")}"
                );
            }

            else
            {
                Log.Verbose("code panes: hold released, nothing heard while held");
            }
        }

        if (refresh)
        {
            Refresh();
        }

        if (frame)
        {
            FrameChanged?.Invoke();
        }

        if (destroy)
        {
            WindowDestroyed?.Invoke();
        }

        if (stir)
        {
            SurfaceStirred?.Invoke();
        }
    }

    private sealed class HoldToken : IDisposable
    {
        private CodePaneTracker? _tracker;

        public HoldToken(CodePaneTracker tracker) => _tracker = tracker;

        public void Dispose()
        {
            var tracker = _tracker;
            _tracker = null;
            tracker?.Release();
        }
    }

    /// <summary>Rebuilds the picture from both sources.</summary>
    public void Refresh()
    {
        if (_holds > 0)
        {
            _heldRefresh = true;
            return;
        }

        // Reading window rectangles can itself raise events on some systems. Re-entering here
        // would recurse without bound - but DROPPING the re-entrant call loses the burst's
        // tail, and the tail is where the truth lives: closing a hidden pane fires its destroy
        // events while the refresh its hide events started is still running, that refresh
        // still sees the dying window, and with the trailing events swallowed the strip showed
        // a closed module's tab until something else stirred ("the tab X doesn't close it",
        // 2026-08-04, second life). Queued instead of dropped, with a bounded trailing loop:
        // one more pass sees the settled truth, and the cap keeps a self-raising read from
        // becoming the recursion the guard was built against.
        if (_refreshing)
        {
            _refreshQueued = true;
            return;
        }

        _refreshing = true;

        var refreshStartedAt = Environment.TickCount64;

        try
        {
            var passes = 0;

            do
            {
                _refreshQueued = false;
                RefreshOnce();
            }

            while (_refreshQueued && ++passes < 4);

            Diagnostics.PerfCounters.Refresh(Environment.TickCount64 - refreshStartedAt);

            if (_refreshQueued)
            {
                // The burst outran the trailing passes. Not silently: the picture is declared
                // stale, and the poll the listener arms is what finishes the story once the
                // storm has passed - a teardown's tail once outran every pass here and left a
                // closed module's tab on the strip.
                _refreshDropped = true;
                Log.Verbose("code panes: a burst outran the trailing passes, deferring to the poll");
                RefreshFailed?.Invoke();
            }

            else
            {
                _refreshDropped = false;
            }
        }

        finally
        {
            _refreshing = false;
        }
    }

    private void RefreshOnce()
    {
        try
        {
            var usedCachedComponents = _openComponents is not null;
            var (open, openNames) = _openComponents ??= CacheOpenComponents(ReadOpenComponents());
            var found = FindPaneWindows();

            // The reads succeeded, so the editor is answering again. Said once, with the count,
            // rather than staying silent about a minute of blindness.
            if (_failedRefreshes > 0)
            {
                Log.Info($"code panes: the editor is answering again, after {_failedRefreshes} abandoned refresh(es)");
                _failedRefreshes = 0;
            }

            var updated = new List<CodePane>(found.Count);
            var hadUnmatchedVisiblePane = false;

            for (var attempt = 0; attempt < 2; attempt++)
            {
                updated.Clear();
                hadUnmatchedVisiblePane = false;

                foreach (var window in found)
                {
                    var caption = Win32.ReadWindowText(window);

                    if (CodePaneCaption.IsKnownNonCodePane(caption))
                    {
                        continue;
                    }

                    var component = CodePaneCaption.MatchComponent(caption, openNames);

                    if (component is null)
                    {
                        // Unmatched windows are dropped rather than guessed at. Placing a surface over
                        // the wrong window is worse than placing none. Track visible named misses so a
                        // stale cached _openComponents list gets refreshed once before dropping.
                        if (!string.IsNullOrWhiteSpace(caption) && Win32.IsWindowVisible(window))
                        {
                            hadUnmatchedVisiblePane = true;
                        }

                        continue;
                    }

                    updated.Add(
                        new CodePane(
                            window,
                            component,
                            ReadBounds(window),
                            Win32.IsWindowVisible(window),
                            ProjectOf(open, component, caption)
                        )
                    );
                }

                if (hadUnmatchedVisiblePane && usedCachedComponents)
                {
                    _openComponents = null;
                    usedCachedComponents = false;
                    (open, openNames) = _openComponents ??= CacheOpenComponents(ReadOpenComponents());
                    continue;
                }

                break;
            }

            var changed = !SameAs(updated);

            // Each pass tells the development log what it saw, so a wrong picture names the
            // exact pass that adopted it. Collapses while nothing changes.
            if (Log.VerboseEnabled)
            {
                var composition = string.Join(
                    "|",
                    updated.Select(pane => pane.Component + (pane.IsVisible ? string.Empty : "~"))
                );
                Log.Verbose($"code panes: pass saw {updated.Count} [{composition}]{(changed ? "" : " unchanged")}");
            }

            // Events arrive in bursts and most of them change nothing. Telling listeners that
            // nothing changed would make every one of them re-do its own work, which for a surface
            // positioned over a pane means moving a window that is already in the right place.
            if (!changed)
            {
                return;
            }

            _panes.Clear();
            _panes.AddRange(updated);

            Changed?.Invoke(_panes);
        }

        catch (Exception ex)
        {
            // The editor stops answering while it runs the developer's code and while it tears
            // windows down, and its refusals arrive as more than one exception type. Expected,
            // but not once per window event: a run that lasts a minute used to write two
            // thousand identical lines. The first failure is reported, the repetition is
            // summarised, and the recovery above closes the story.
            _failedRefreshes++;

            if (_failedRefreshes == 1 || _failedRefreshes % 200 == 0)
            {
                var detail = ex is COMException com ? $"0x{com.HResult:X8}" : $"{ex.GetType().Name}: {ex.Message}";
                Log.Info($"code panes: refresh abandoned, {detail} ({_failedRefreshes} in a row)");
            }

            else
            {
                // The failures between the loud ones, for the development log: a silent
                // stretch of retries once hid a strip that stayed stale for seconds.
                Log.Verbose($"code panes: refresh abandoned ({_failedRefreshes} in a row)");
            }

            RefreshFailed?.Invoke();
        }
    }

    private static (List<OpenComponent> Components, string[] Names) CacheOpenComponents(List<OpenComponent> open)
    {
        var names = new string[open.Count];

        for (var i = 0; i < open.Count; i++)
        {
            names[i] = open[i].Name;
        }

        return (open, names);
    }

    /// <summary>True when a freshly built list is identical to the one already published.</summary>
    private bool SameAs(List<CodePane> updated)
    {
        if (updated.Count != _panes.Count)
        {
            return false;
        }

        for (var i = 0; i < updated.Count; i++)
        {
            if (updated[i] != _panes[i])
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>Whether the current episode of an unavailable pane list has been reported.</summary>
    private bool _paneListUnavailableLogged;

    /// <summary>
    /// Names a pane window may legitimately be showing.
    ///
    /// The editor's own pane list is asked first, because it is exact. It is also fragile: after
    /// a pane closes it can spend a long time refusing every read while the rest of the object
    /// model answers normally. When that happens the component names of every project stand in.
    /// A pane window's caption can only name a component, so matching against the superset
    /// changes nothing for windows that exist, and it keeps the tracker alive, which is what
    /// keeps tabs switchable, while the pane list sulks.
    /// </summary>
    /// <summary>
    /// The project a matched component belongs to, when exactly one open component carries the
    /// name. Two projects sharing the name means the caption alone cannot say, and null is the
    /// honest answer rather than a guess.
    /// </summary>
    private static string? ProjectOf(List<OpenComponent> open, string component, string? caption)
    {
        string? project = null;
        var matches = 0;

        foreach (var candidate in open)
        {
            if (string.Equals(candidate.Name, component, StringComparison.OrdinalIgnoreCase))
            {
                matches++;
                project = candidate.Project;
            }
        }

        if (matches == 1)
        {
            return project;
        }

        // When multiple open projects hold a component of the same name and the window caption
        // carries a host project prefix (such as Access "MyDb - Form_Main (Code)"), match that
        // prefix against the open components' project names.
        if (matches > 1 && CodePaneCaption.ProjectPrefix(caption, component) is { Length: > 0 } prefix)
        {
            string? prefixProject = null;
            var prefixMatches = 0;

            foreach (var candidate in open)
            {
                if (
                    string.Equals(candidate.Name, component, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(candidate.ProjectName, prefix, StringComparison.OrdinalIgnoreCase)
                )
                {
                    prefixMatches++;
                    prefixProject = candidate.Project;
                }
            }

            if (prefixMatches == 1)
            {
                return prefixProject;
            }
        }

        return null;
    }

    private List<OpenComponent> ReadOpenComponents()
    {
        try
        {
            var names = ReadPaneComponents();
            _paneListUnavailableLogged = false;
            return names;
        }

        catch (Exception ex)
        {
            if (!_paneListUnavailableLogged)
            {
                _paneListUnavailableLogged = true;
                var stage = ex.Data["stage"] as string ?? "?";
                Log.Info(
                    $"code panes: the pane list is unavailable at {stage} "
                        + $"({ex.GetType().Name}: {ex.Message}); matching against every project component"
                );
            }

            return ReadAllComponentNames();
        }
    }

    /// <summary>The exact list, from the editor's pane collection, with the failing step named.</summary>
    private List<OpenComponent> ReadPaneComponents()
    {
        var stage = "CodePanes";

        try
        {
            var names = new List<OpenComponent>();

            using var panes = _editor.GetObject("CodePanes");

            if (panes is null)
            {
                return names;
            }

            stage = "Count";
            var count = panes.GetInt32("Count");

            for (var i = 1; i <= count; i++)
            {
                stage = $"Item({i})";
                using var pane = panes.GetItem(i);
                stage = $"Item({i}).CodeModule";
                using var module = pane?.GetObject("CodeModule");
                stage = $"Item({i}).Parent";
                using var component = module?.GetObject("Parent");

                stage = $"Item({i}).Name";
                var name = component?.GetString("Name");

                if (!string.IsNullOrEmpty(name))
                {
                    var (projectId, projectName) = ProjectInfoOf(component!);
                    names.Add(new OpenComponent(name, projectId, projectName));
                }
            }

            return names;
        }

        catch (Exception ex)
        {
            ex.Data["stage"] = stage;
            throw;
        }
    }

    /// <summary>
    /// Identity and VBA project name of the project that owns a component, or nulls when it will
    /// not say. One more hop than the component read itself (the component's collection's parent
    /// is the project) and deliberately forgiving: a pane whose project cannot be named is still a
    /// pane.
    /// </summary>
    private static (string? Id, string? Name) ProjectInfoOf(DispatchObject component)
    {
        try
        {
            using var collection = component.GetObject("Collection");
            using var project = collection?.GetObject("Parent");

            if (project is null)
            {
                return (null, null);
            }

            var identity = ProjectReader.Identity(project);
            var projectName = project.GetString("Name");
            return (identity.Id, projectName);
        }

        catch (Exception)
        {
            return (null, null);
        }
    }

    /// <summary>Every component in every project: the superset the fallback matches against.</summary>
    private List<OpenComponent> ReadAllComponentNames()
    {
        var names = new List<OpenComponent>();

        using var projects = _editor.GetObject("VBProjects");
        var projectCount = projects?.GetInt32("Count") ?? 0;

        for (var i = 1; i <= projectCount; i++)
        {
            try
            {
                using var project = projects!.GetItem(i);

                if (project is null)
                {
                    continue;
                }

                var identity = ProjectReader.Identity(project).Id;
                var projectName = project.GetString("Name");
                using var components = project.GetObject("VBComponents");
                var componentCount = components?.GetInt32("Count") ?? 0;

                for (var j = 1; j <= componentCount; j++)
                {
                    using var component = components!.GetItem(j);
                    var name = component?.GetString("Name");

                    if (!string.IsNullOrEmpty(name))
                    {
                        names.Add(new OpenComponent(name, identity, projectName));
                    }
                }
            }

            catch (Exception)
            {
                // A project that will not answer contributes nothing; the others still do.
            }
        }

        return names;
    }

    /// <summary>
    /// Every visible window of the pane class, anywhere under the editor frame.
    ///
    /// Enumerated rather than walked as direct children: the panes are not all at the same depth,
    /// and asking only for direct children finds none of the docked ones.
    /// </summary>
    internal static unsafe HashSet<nint> VisiblePanes()
    {
        var visible = new HashSet<nint>();
        var gc = GCHandle.Alloc(visible);

        try
        {
            var ours = Win32.GetCurrentProcessId();
            var param = GCHandle.ToIntPtr(gc);

            nint frame = 0;

            while ((frame = Win32.FindWindowEx(0, frame, FrameClass, null)) != 0)
            {
                Win32.GetWindowThreadProcessId(frame, out var owner);

                if (owner != ours)
                {
                    continue;
                }

                Win32.EnumChildWindows(frame, (nint)(delegate* unmanaged<nint, nint, int>)&OnVisiblePane, param);
            }

            return visible;
        }

        finally
        {
            gc.Free();
        }
    }

    /// <summary>
    /// The pane-class window carrying this exact caption, visible or hidden, or zero.
    ///
    /// This is how the Immediate window is identified: the object model names its localised
    /// caption, the handle carries the same caption, and neither changes with visibility - so
    /// the identification cannot lose the race that diffing visible panes across an
    /// asynchronous hide loses. The caption is unique among the editor's tool windows; code
    /// panes carry their module titles.
    /// </summary>
    internal static unsafe nint FindPaneByCaption(string caption) => FindByCaption(caption, paneClassOnly: true);

    /// <summary>
    /// Locates the VBE Immediate window by its localized caption whether it is docked inside the
    /// VBE frame or floating as a top-level tool palette (#551).
    /// </summary>
    internal static nint FindImmediateWindowByCaption(string caption)
    {
        var docked = FindPaneByCaption(caption);

        if (docked != 0)
        {
            return docked;
        }

        var top = FindTopLevelByCaption(caption);

        if (top == 0)
        {
            return 0;
        }

        if (string.Equals(Win32.ReadClassName(top), PaneClass, StringComparison.OrdinalIgnoreCase))
        {
            return top;
        }

        var children = FindChildrenByClass(top, PaneClass);
        return children.Count > 0 ? children[0] : top;
    }

    /// <summary>
    /// The frame descendant carrying this exact caption regardless of window class, or zero.
    ///
    /// The pane-class filter above is right for the Immediate window, which shares its class with
    /// the code panes. The Object Browser does not - its class is its own - so callers locating an
    /// arbitrary tool window by its object-model caption match on the caption alone. Tool captions
    /// are localised words like "Locals"; module panes carry their file-qualified titles, so the
    /// two vocabularies do not collide.
    /// </summary>
    internal static unsafe nint FindChildByCaption(string caption) => FindByCaption(caption, paneClassOnly: false);

    private sealed class CaptionSearch(string wanted, bool paneClassOnly)
    {
        public readonly string Wanted = wanted;
        public readonly bool PaneClassOnly = paneClassOnly;
        public nint Found;
    }

    private sealed class ClassSearch(string wanted)
    {
        public readonly string Wanted = wanted;
        public readonly List<nint> Found = [];
    }

    private static unsafe nint FindByCaption(string caption, bool paneClassOnly)
    {
        var state = new CaptionSearch(caption, paneClassOnly);
        var gc = GCHandle.Alloc(state);

        try
        {
            var ours = Win32.GetCurrentProcessId();
            var param = GCHandle.ToIntPtr(gc);

            nint frame = 0;

            while (state.Found == 0 && (frame = Win32.FindWindowEx(0, frame, FrameClass, null)) != 0)
            {
                Win32.GetWindowThreadProcessId(frame, out var owner);

                if (owner != ours)
                {
                    continue;
                }

                Win32.EnumChildWindows(frame, (nint)(delegate* unmanaged<nint, nint, int>)&OnCaptionCandidate, param);
            }

            return state.Found;
        }

        finally
        {
            gc.Free();
        }
    }

    /// <summary>
    /// The top-level window in this process carrying this exact caption, or zero. This is how a
    /// FLOATING tool palette is found: it is nobody's child, so the frame walks above cannot
    /// reach it.
    /// </summary>
    internal static unsafe nint FindTopLevelByCaption(string caption)
    {
        var state = new CaptionSearch(caption, paneClassOnly: false);
        var gc = GCHandle.Alloc(state);

        try
        {
            Win32.EnumWindows(
                (nint)(delegate* unmanaged<nint, nint, int>)&OnTopLevelCaptionCandidate,
                GCHandle.ToIntPtr(gc)
            );
            return state.Found;
        }

        finally
        {
            gc.Free();
        }
    }

    [UnmanagedCallersOnly]
    private static int OnTopLevelCaptionCandidate(nint window, nint parameter)
    {
        try
        {
            if (parameter == 0 || GCHandle.FromIntPtr(parameter).Target is not CaptionSearch state)
            {
                return 0;
            }

            Win32.GetWindowThreadProcessId(window, out var owner);

            if (owner == Win32.GetCurrentProcessId() && Win32.ReadWindowText(window) == state.Wanted)
            {
                state.Found = window;
                return 0;
            }
        }

        catch
        {
            // Nothing may escape into the enumeration.
        }

        return 1;
    }

    /// <summary>Every descendant of a window carrying this exact class.</summary>
    internal static unsafe List<nint> FindChildrenByClass(nint root, string className)
    {
        var state = new ClassSearch(className);
        var gc = GCHandle.Alloc(state);

        try
        {
            Win32.EnumChildWindows(
                root,
                (nint)(delegate* unmanaged<nint, nint, int>)&OnClassCandidate,
                GCHandle.ToIntPtr(gc)
            );
            return state.Found;
        }

        finally
        {
            gc.Free();
        }
    }

    [UnmanagedCallersOnly]
    private static int OnClassCandidate(nint window, nint parameter)
    {
        try
        {
            if (
                parameter != 0
                && GCHandle.FromIntPtr(parameter).Target is ClassSearch state
                && Win32.ReadClassName(window) == state.Wanted
            )
            {
                state.Found.Add(window);
            }
        }

        catch
        {
            // Nothing may escape into the enumeration.
        }

        return 1;
    }

    [UnmanagedCallersOnly]
    private static int OnCaptionCandidate(nint window, nint parameter)
    {
        try
        {
            if (parameter == 0 || GCHandle.FromIntPtr(parameter).Target is not CaptionSearch state)
            {
                return 0;
            }

            if (
                (!state.PaneClassOnly || Win32.ReadClassName(window) == PaneClass)
                && Win32.ReadWindowText(window) == state.Wanted
            )
            {
                state.Found = window;
                return 0;
            }
        }

        catch
        {
            // Nothing may escape into the enumeration.
        }

        return 1;
    }

    [UnmanagedCallersOnly]
    private static int OnVisiblePane(nint window, nint parameter)
    {
        try
        {
            if (
                parameter != 0
                && GCHandle.FromIntPtr(parameter).Target is HashSet<nint> visible
                && Win32.IsWindowVisible(window)
                && Win32.ReadClassName(window) == PaneClass
            )
            {
                visible.Add(window);
            }
        }

        catch
        {
            // Nothing may escape into the enumeration.
        }

        return 1;
    }

    private unsafe List<nint> FindPaneWindows()
    {
        _candidates.Clear();

        var frame = FindEditorFrame();

        if (frame == 0)
        {
            return _candidates;
        }

        var gc = GCHandle.Alloc(_candidates);

        try
        {
            Win32.EnumChildWindows(
                frame,
                (nint)(delegate* unmanaged<nint, nint, int>)&OnChildWindow,
                GCHandle.ToIntPtr(gc)
            );
        }

        finally
        {
            gc.Free();
        }

        return _candidates;
    }

    [UnmanagedCallersOnly]
    private static int OnChildWindow(nint window, nint parameter)
    {
        try
        {
            if (
                parameter != 0
                && GCHandle.FromIntPtr(parameter).Target is List<nint> candidates
                && Win32.ReadClassName(window) == PaneClass
            )
            {
                candidates.Add(window);
            }
        }

        catch
        {
            // Nothing may escape into the enumeration.
        }

        return 1;
    }

    /// <summary>Finds the editor's own frame window, which every pane is a descendant of.</summary>
    private nint FindEditorFrame()
    {
        // Starting from a pane we already know is cheapest when we have one.
        foreach (var pane in _panes)
        {
            if (Win32.IsWindow(pane.Window))
            {
                var root = Win32.GetAncestor(pane.Window, Win32.GaRoot);

                if (root != 0 && Win32.ReadClassName(root) == FrameClass)
                {
                    return root;
                }
            }
        }

        return MainWindow();
    }

    /// <summary>The editor's frame window, found without needing any pane to exist.</summary>
    internal static nint FindFrame() => MainWindow();

    /// <summary>
    /// The pane's client area in screen coordinates: the part that shows text, without the pane's
    /// own borders.
    ///
    /// The client area rather than the window rectangle, because a pane maximised inside the
    /// editor's document area has a window rectangle that reaches outside it. Its own borders and
    /// the space its caption would occupy sit above and to the left of the area anything is drawn
    /// in. A surface placed on the window rectangle is pushed up out of view by exactly that much,
    /// and shows the module scrolled down by the first couple of lines.
    /// </summary>
    private static unsafe PixelRect ReadBounds(nint window)
    {
        Rect client;

        if (!Win32.GetClientRect(window, &client))
        {
            return default;
        }

        var corners = stackalloc Point[2];
        corners[0] = new Point
        {
            X = client.Left,
            Y = client.Top
        };
        corners[1] = new Point
        {
            X = client.Right,
            Y = client.Bottom
        };

        // A destination of zero means the screen.
        Marshal.SetLastSystemError(0);

        if (Win32.MapWindowPoints(window, 0, corners, 2) == 0 && Marshal.GetLastSystemError() != 0)
        {
            return default;
        }

        return new PixelRect(
            Math.Min(corners[0].X, corners[1].X),
            Math.Min(corners[0].Y, corners[1].Y),
            Math.Max(corners[0].X, corners[1].X),
            Math.Max(corners[0].Y, corners[1].Y)
        );
    }

    public void Dispose()
    {
        _hook?.Dispose();
        _hook = null;
        _panes.Clear();
    }
}
