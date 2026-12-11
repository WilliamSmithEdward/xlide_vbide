using System.Runtime.InteropServices;
using System.Runtime.InteropServices.Marshalling;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.WebView;

/// <summary>
/// One browser surface hosted in one window.
///
/// Creation is asynchronous in two stages and neither stage can be waited on: the environment
/// arrives on a callback, and the controller arrives on a second callback raised from the first.
/// Both callbacks come back on the thread that started the work, which is the host user interface
/// thread, delivered through the message loop Excel is already running. Nothing here may block
/// waiting for them, because the loop that delivers them is the loop that would be blocked.
///
/// Everything on this type runs on that one thread, including the message callbacks. There is no
/// synchronisation here and none is wanted: an apartment-bound object protected by a lock hides
/// the fact that a call from another thread was already wrong before the lock was reached.
/// </summary>
internal sealed class WebView2Surface : IDisposable
{
    private static bool _loaderLoaded;

    private readonly nint _parentWindow;

    private ComHandle<ICoreWebView2Environment>? _environment;
    private ComHandle<ICoreWebView2Controller>? _controller;
    private ComHandle<ICoreWebView2>? _webView;

    /// <summary>
    /// The same content surface asked for a later revision of its interface, or null on a runtime
    /// that predates it. Everything the shell document does not need goes through this: the folder
    /// mapping and the message channel both arrived after the first revision.
    /// </summary>
    private ComHandle<ICoreWebView2_3>? _view;

    private EnvironmentOptions? _environmentOptions;
    private EnvironmentCompletedHandler? _environmentHandler;
    private ControllerCompletedHandler? _controllerHandler;
    private NavigationCompletedHandler? _navigationHandler;
    private WebMessageReceivedHandler? _messageHandler;
    private AcceleratorKeyPressedHandler? _acceleratorHandler;

    /// <summary>Serves the bundle over loopback; the folder mapping is the fallback behind it.</summary>
    private LoopbackPageServer? _pageServer;
    private EventRegistrationToken _navigationCompletedToken;
    private EventRegistrationToken _webMessageReceivedToken;
    private EventRegistrationToken _acceleratorKeyPressedToken;

    private PixelRect _bounds;
    private bool _disposed;
    private bool _reportedUnhandledMessage;

    private WebView2Surface(nint parentWindow, PixelRect bounds)
    {
        _parentWindow = parentWindow;
        _bounds = bounds;
    }

    /// <summary>
    /// Begins creating a browser inside <paramref name="parentWindow"/>. Returns as soon as the
    /// work is started; nothing is rendered until the two callbacks have run. The optional
    /// <paramref name="entryQuery"/> rides the bundle navigation ("?view=..."), which is how a
    /// second surface - the Object Browser palette - boots the same bundle into a different
    /// page. A companion surface can reuse <paramref name="environmentSource"/>'s environment
    /// so host changes to WebView2 environment variables cannot split their browser options.
    /// </summary>
    public static WebView2Surface? Start(
        nint parentWindow,
        PixelRect bounds,
        string entryQuery = "",
        WebView2Surface? environmentSource = null)
    {
        if (parentWindow == 0)
        {
            return null;
        }

        var surface = new WebView2Surface(parentWindow, bounds);
        surface._entryQuery = entryQuery;
        if (environmentSource is not null)
        {
            if (environmentSource._disposed || environmentSource._environment is null)
            {
                Log.Error("webview: the companion's environment is not ready");
                return null;
            }

            // Office can set WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS after our first surface
            // starts. Creating another environment then fails with ERROR_INVALID_STATE.
            // Borrow takes an independent COM reference, released with this surface.
            Log.Info("webview: reusing the editor environment for a companion surface");
            surface.OnEnvironmentCreated(0, environmentSource._environment.Pointer);
            return surface;
        }

        return surface.BeginEnvironment() ? surface : null;
    }

    /// <summary>Appended to the bundle's entry address on navigation.</summary>
    private string _entryQuery = string.Empty;

    /// <summary>
    /// Where dev builds put the browser's DevTools protocol: a free port picked once per
    /// process, or ZERO in a shipped build, which is how the discovery file says "not here".
    /// The branch that first built this pinned 9333, and a second Excel then either collided
    /// or shared a browser cluster with the first, mixing their targets on one socket - the
    /// developer runs several Excels, so the port is per instance and the discovery file is
    /// how tools learn it.
    ///
    /// THIS ONE DOES NOT SHIP, AND IT IS NOT PART OF THE API. When the xlide api went into the
    /// release build the natural question was whether this went with it; it does not, and the
    /// difference is authentication. The api door is token-gated - a caller has to have read a
    /// file only this user can read. The DevTools protocol is not gated at all, and it is asked
    /// for here with `--remote-allow-origins=*`: anything that can reach the port drives the
    /// browser completely, reads the page, and runs script in it, with no credential of any
    /// kind. That is a different order of capability from the door beside it, nothing in the
    /// api needs it (the eval route talks to the WebView in-process), and the harness that does
    /// need it only ever runs against a dev build.
    /// </summary>
    public static readonly int DevToolsPort = PickFreeLoopbackPort();

    private static int PickFreeLoopbackPort()
    {
#if DEBUG
        var probe = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
        probe.Start();
        var port = ((System.Net.IPEndPoint)probe.LocalEndpoint).Port;
        probe.Stop();
        return port;
#else
        // No protocol asked for, so no port to name. Zero is what the discovery file carries, and
        // a client reading zero knows there is nothing to attach to rather than guessing.
        return 0;
#endif
    }

    /// <summary>Which surface this is, as the message tap names it: "editor" or "palette".</summary>
    public string DebugName { get; set; } = "surface";

    /// <summary>
    /// Runs script in the live page and hands back its result as JSON, for the xlide api's
    /// eval route. The browser answers on the thread that owns it, which is the host thread,
    /// so the caller must already be on it and must not block waiting: the answer arrives
    /// through the callback, and the api route parks it where the next request can collect it.
    ///
    /// IT SHIPS NOW, AND THAT CHANGED WHAT THIS IS. It used to say "the product never runs script
    /// it did not ship", which was true while this compiled only in Debug. With the api in the
    /// release build the honest statement is narrower: the product runs no script of its own that
    /// it did not ship, and runs a caller's script only when someone has opened the api door and
    /// that caller holds the door's token. The capability is exactly as trusted as the door is.
    /// </summary>
    public bool ExecuteScript(string javaScript, Action<int, string> completed)
    {
        var view = _view;
        if (view is null)
        {
            return false;
        }

        // Rooted until it fires, then un-rooted BY firing. The handler has to survive the round
        // trip because nothing else holds it and a collected one would be a callback into freed
        // memory, but "until it fires" was only ever half-implemented: the list grew by one entry
        // per script and the method that drains it had no caller, so every eval left a handler and
        // the COM wrapper CreateCallback made for it alive for the life of the surface.
        ExecuteScriptCompletedHandler? handler = null;
        handler = new ExecuteScriptCompletedHandler((code, json) =>
        {
            try
            {
                completed(code, json);
            }
            finally
            {
                ForgetScriptHandler(handler!);
            }
        });

        var callback = CreateCallback(handler, WebViewIid.ExecuteScriptCompletedHandler);
        if (callback == 0)
        {
            return false;
        }

        try
        {
            _pendingScripts.Add(handler);

            // A refused call never completes, so it never un-roots itself either.
            var ran = view.Target.ExecuteScript(javaScript, callback) >= 0;
            if (!ran)
            {
                ForgetScriptHandler(handler);
            }

            return ran;
        }
        finally
        {
            Marshal.Release(callback);
        }
    }

    /// <summary>
    /// Handlers for script calls still in flight. Touched only on the host thread: ExecuteScript
    /// requires its caller to be there already, and the browser answers on the same thread.
    /// </summary>
    private readonly List<object> _pendingScripts = [];

    internal void ForgetScriptHandler(object handler) => _pendingScripts.Remove(handler);

    /// <summary>
    /// The last messages over every surface's wire, kept for the xlide api's messages
    /// route. Protocol mysteries ("did the page ever post it?") become one request. A
    /// bounded ring: old traffic falls off, long payloads are cut, and none of this
    /// exists in Release.
    /// </summary>
    internal static class MessageTap
    {
        public sealed record Entry(long Seq, string At, string Surface, string Direction, string Text);

#if DEBUG
        private const int Keep = 200;
        private const int LongestText = 2048;
        private static long _nextSeq;
#endif
        private static readonly object TapGate = new();
        private static readonly Queue<Entry> Entries = new(
#if DEBUG
            Keep + 1
#else
            0
#endif
        );
        private static long _toPage;
        private static long _toHost;

        /// <summary>Lifetime totals per direction, for the stats route's rate arithmetic.</summary>
        public static (long ToPage, long ToHost) Totals =>
            (System.Threading.Interlocked.Read(ref _toPage), System.Threading.Interlocked.Read(ref _toHost));

        public static void Record(string surface, string direction, string text)
        {
            if (direction == "toPage")
            {
                System.Threading.Interlocked.Increment(ref _toPage);
            }
            else
            {
                System.Threading.Interlocked.Increment(ref _toHost);
            }

#if DEBUG
            var entry = new Entry(
                System.Threading.Interlocked.Increment(ref _nextSeq),
                DateTime.Now.ToString("HH:mm:ss.fff", System.Globalization.CultureInfo.InvariantCulture),
                surface,
                direction,
                text.Length > LongestText ? text[..LongestText] : text);

            lock (TapGate)
            {
                Entries.Enqueue(entry);
                while (Entries.Count > Keep)
                {
                    Entries.Dequeue();
                }
            }
#endif
        }

        public static Entry[] Snapshot(int last)
        {
            lock (TapGate)
            {
                return [.. Entries.Skip(Math.Max(0, Entries.Count - last))];
            }
        }
    }

    /// <summary>
    /// Raised with the text of each message the page posts through
    /// window.chrome.webview.postMessage. Invoked on the host user interface thread, inside the
    /// browser's own callback, so the handler does only enough work to hand the message on.
    /// </summary>
    public Action<string>? MessageReceived { get; set; }

    /// <summary>
    /// Asked about each accelerator key before the page sees it. Return true to claim the key, which
    /// stops the document acting on it as well.
    /// </summary>
    public Func<uint, bool>? AcceleratorPressed { get; set; }

    /// <summary>
    /// Sizes the browser to the window's client area. Idempotent: an unchanged size is not
    /// re-sent, so callers may assert the bounds freely - placement does, on every pass, which
    /// is what keeps a resize message that never arrived from leaving the page laid out for a
    /// width the window no longer has (the clipped minimap of 2026-08-05).
    /// </summary>
    public void SetBounds(PixelRect bounds)
    {
        _bounds = bounds;

        var controller = _controller;
        if (controller is null || _appliedBounds == bounds)
        {
            return;
        }

        var rect = new Rect
        {
            Left = bounds.Left,
            Top = bounds.Top,
            Right = bounds.Right,
            Bottom = bounds.Bottom,
        };

        controller.Target.PutBounds(rect);
        _appliedBounds = bounds;
        Log.Verbose($"webview: bounds {bounds.Width}x{bounds.Height}");
    }

    /// <summary>The bounds the controller last accepted; null until it exists to accept any.</summary>
    private PixelRect? _appliedBounds;

    /// <summary>
    /// Scales the whole page: text, icons, spacing and every dialog in it, as the browser's own
    /// zoom does. This is the interface text size (#202). The page's stylesheet is fixed pixel
    /// values, and scaling the text alone would leave it in rows and buttons sized for the old
    /// text; the browser's zoom scales the layout with it and keeps pointer coordinates honest,
    /// which a CSS transform or a `zoom` rule does not for the editor inside. Remembered when
    /// asked before the controller exists, and applied the moment it does.
    /// </summary>
    public void SetZoomFactor(double factor)
    {
        if (double.IsNaN(factor) || factor <= 0)
        {
            return;
        }

        _zoomFactor = factor;

        var controller = _controller;
        if (controller is null || Math.Abs(_appliedZoomFactor - factor) < 0.0005)
        {
            return;
        }

        var result = controller.Target.PutZoomFactor(factor);
        if (result < 0)
        {
            Log.Warn($"webview: the zoom factor {factor:0.###} was refused (0x{result:X8})");
            return;
        }

        _appliedZoomFactor = factor;
        Log.Info($"webview: {DebugName} zoom factor {factor:0.###}");
    }

    private double _zoomFactor = 1;

    /// <summary>What the controller last accepted. A fresh controller starts at 1.</summary>
    private double _appliedZoomFactor = 1;

    /// <summary>Gives keyboard focus to the browser.</summary>
    public void Focus() => _controller?.Target.MoveFocus(MoveFocusReason.Programmatic);

    /// <summary>
    /// Serves <paramref name="folderPath"/> under <paramref name="hostName"/>, so its contents are
    /// reachable at https://hostName/... inside this browser and nowhere else.
    ///
    /// The access kind is DENY_CORS rather than ALLOW. Both serve the folder to the document loaded
    /// from the mapped host; ALLOW additionally serves it to requests from any other origin the
    /// browser ever loads, which would make a directory inside the install readable by an arbitrary
    /// page. Nothing the editor surface does needs that.
    ///
    /// The mapping is a property of the content surface and survives navigation, so it is set once
    /// rather than before each navigation.
    /// </summary>
    /// <returns>False when the runtime is too old to map folders, or when the browser refused.</returns>
    public bool SetContentRoot(string hostName, string folderPath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(hostName);
        ArgumentException.ThrowIfNullOrWhiteSpace(folderPath);

        var view = _view;
        if (view is null)
        {
            Log.Warn($"webview: cannot map {hostName}, this runtime has no folder mapping");
            return false;
        }

        var hr = view.Target.SetVirtualHostNameToFolderMapping(hostName, folderPath, HostResourceAccessKind.DenyCors);
        if (hr < 0)
        {
            Log.Error($"webview: SetVirtualHostNameToFolderMapping({hostName}) returned 0x{hr:X8}");
            return false;
        }

        Log.Info($"webview: {hostName} maps to {folderPath}");
        return true;
    }

    /// <summary>
    /// Navigates the surface to an address.
    ///
    /// Goes through the first revision of the interface, which every runtime has. Only the mapping
    /// that makes a virtual host name resolve needs the later one, so a caller that has already
    /// mapped a root can navigate to it here without a second capability check.
    /// </summary>
    /// <returns>False when the browser is not up yet, or when it refused the address.</returns>
    public bool NavigateToUrl(string url)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(url);

        var view = _webView;
        if (view is null)
        {
            Log.Warn($"webview: cannot navigate to {url}, no content surface");
            return false;
        }

        var hr = view.Target.Navigate(url);
        if (hr < 0)
        {
            Log.Error($"webview: Navigate({url}) returned 0x{hr:X8}");
            return false;
        }

        Log.Info($"webview: navigating to {url}");
        return true;
    }

    /// <summary>
    /// Posts a message to the page, where it arrives as the data of a message event on
    /// window.chrome.webview.
    ///
    /// Sent as a string, not as JSON, which is what makes the channel symmetric: the page posts
    /// text and receives text, and the JSON lives inside that text in both directions. Posting as
    /// JSON would deliver a parsed object one way and a string the other, and would also fail the
    /// call outright on malformed input rather than letting the far side reject it.
    ///
    /// Nothing is queued. A message posted before the page exists is discarded by the browser, so
    /// callers post in response to something the page did.
    /// </summary>
    /// <returns>False when the browser is not up yet, or when it refused the message.</returns>
    public bool PostMessage(string json)
    {
        ArgumentNullException.ThrowIfNull(json);

        var view = _view;
        if (view is null)
        {
            Log.Warn("webview: a message was posted before the content surface existed, discarding it");
            return false;
        }

        var hr = view.Target.PostWebMessageAsString(json);
        if (hr < 0)
        {
            Log.Error($"webview: PostWebMessageAsString returned 0x{hr:X8}{KnownHresult(hr)}");
            return false;
        }

        MessageTap.Record(DebugName, "toPage", json);
        return true;
    }

    /// <summary>
    /// Names the failure codes this integration has actually met, so a support log reads as a
    /// diagnosis rather than a puzzle. An unknown code stays a bare number honestly.
    /// </summary>
    private static string KnownHresult(int hr) => hr switch
    {
        unchecked((int)0x802A000C) => " (UI_E_WRONG_THREAD: called off the browser's own thread)",
        unchecked((int)0x8001010E) => " (RPC_E_WRONG_THREAD)",
        unchecked((int)0x80070005) => " (E_ACCESSDENIED)",
        unchecked((int)0x8007139F) => " (ERROR_INVALID_STATE: the browser is gone or not up yet)",
        _ => string.Empty,
    };

    private bool BeginEnvironment()
    {
        if (!EnsureLoaderLoaded())
        {
            return false;
        }

        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

        // Profiles left by hosts that are gone, cleaned up off the host thread so startup is
        // never blocked deleting stale Chromium caches. Only a confirmed missing PID is removed;
        // access-denied errors (for example an elevated host) are treated as alive.
        _ = Task.Run(() => WebViewPaths.SweepAbandonedProfiles(localAppData, static pid =>
        {
            if (pid == Environment.ProcessId)
            {
                return true;
            }

            try
            {
                using var held = System.Diagnostics.Process.GetProcessById(pid);
                return !held.HasExited;
            }
            catch (ArgumentException)
            {
                // No such process: the folder is abandoned.
                return false;
            }
            catch (Exception)
            {
                // Cannot inspect (for example an elevated Office instance): leave its profile alone.
                return true;
            }
        }));

        // PER PROCESS. WebView2 locks this folder, and a second Excel pointed at the same one
        // never finishes creating its environment: the add-in loads, the door answers, and the
        // page behind the loader never boots. See WebViewPaths.UserDataFolder.
        var userDataFolder = WebViewPaths.UserDataFolder(localAppData, Environment.ProcessId);

        try
        {
            // The browser writes a profile, a cache, and lock files here on first use. The install
            // directory would be the obvious place and is the wrong one: it is not writable by the
            // user the host runs as.
            System.IO.Directory.CreateDirectory(userDataFolder);
        }
        catch (Exception ex)
        {
            Log.Error($"webview: could not create the user data folder at {userDataFolder}", ex);
            return false;
        }

        /*
         * EVERY SURFACE COST A FAILED WINDOWS SIGN-IN, and ten lock the account.
         *
         * WebView2 runtimes 152 to 154 call LogonUser with an invalid password as the current user
         * each time an environment is created (MicrosoftEdge/WebView2Feedback#5722): a Security
         * event 4625, and Windows 11's default policy locks a local account after ten in ten
         * minutes. Every surface this shim opened was one, the live harness opens Office over and
         * over, and the owner's machine logged 176 of them and 11 lockouts in one day (#29). The
         * feature behind it is AutofillAiWalletPrivatePasses, and turning it off is the workaround
         * in circulation until a fixed runtime ships; this line comes out when one does.
         *
         * THROUGH THE ENVIRONMENT'S OWN OPTIONS, not WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS, which
         * the dev build used to set. That variable belongs to the whole Office process, so every
         * WebView2 Office creates in it later inherits ours, and one of them passing its own
         * --disable-features would leave Chromium keeping only the last. The options reach the
         * environments this shim creates and no others. Both surfaces in a process - the editor
         * and the Object Browser's palette - pass the same options for the same folder, so the two
         * environments sharing it cannot disagree about them; both were created with these, and
         * the count of failed sign-ins stayed at 0 through the two (measured 2026-09-22).
         */
        var arguments = "--disable-features=AutofillAiWalletPrivatePasses";

#if DEBUG
        // Dev builds open the browser's own DevTools protocol on a per-process local port, so
        // the harness can drive the LIVE surfaces semantically - real events on real elements -
        // instead of posting mouse messages at measured pixel coordinates (which cannot make
        // a double-click at all; the Object Browser's navigate leg went unpinned for a day).
        // A per-process port also gives each Excel instance its own browser cluster, so two
        // sessions never mix their targets on one socket. Never in Release: this block does not
        // exist there, and the gate fails a Release binary that carries either flag.
        arguments += $" --remote-debugging-port={DevToolsPort} --remote-allow-origins=*";
        Log.Info($"webview: dev build; DevTools protocol requested on 127.0.0.1:{DevToolsPort}");
#endif

        // Somebody else's copy of the variable, set before this process loaded the shim, would be
        // read by the loader alongside the options and may take their place - which would put the
        // failed sign-ins back. Said, because nothing else would show it.
        if (Environment.GetEnvironmentVariable("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS") is { Length: > 0 } inherited)
        {
            Log.Warn($"webview: WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS is set in this process ('{inherited}'); "
                + "the browser may take it instead of the options, sign-in workaround included");
        }

        _environmentOptions = new EnvironmentOptions(arguments);
        var options = CreateCallback(_environmentOptions, WebViewIid.EnvironmentOptions);
        if (options == 0)
        {
            // The surface is still worth having without them. Said as an error, because what goes
            // missing with them is the workaround for the failed sign-ins.
            Log.Error("webview: could not expose the environment options to the browser; creating without them");
        }

        _environmentHandler = new EnvironmentCompletedHandler(OnEnvironmentCreated);
        var callback = CreateCallback(_environmentHandler, WebViewIid.EnvironmentCompletedHandler);
        if (callback == 0)
        {
            Log.Error("webview: could not expose the environment callback to the browser");
            if (options != 0)
            {
                Marshal.Release(options);
            }

            return false;
        }

        try
        {
            Log.Info($"webview: creating environment, user data folder {userDataFolder}, browser arguments '{arguments}'");
            var hr = WebView2Loader.CreateCoreWebView2EnvironmentWithOptions(null, userDataFolder, options, callback);
            if (hr < 0)
            {
                Log.Error($"webview: CreateCoreWebView2EnvironmentWithOptions returned 0x{hr:X8}");
                return false;
            }

            return true;
        }
        catch (DllNotFoundException ex)
        {
            Log.Error("webview: the loader library could not be bound", ex);
            return false;
        }
        catch (EntryPointNotFoundException ex)
        {
            Log.Error("webview: the loader library has no environment entry point", ex);
            return false;
        }
        finally
        {
            // The browser took its own reference for the duration of the asynchronous call, to
            // the options as much as the callback, if it keeps them at all.
            Marshal.Release(callback);
            if (options != 0)
            {
                Marshal.Release(options);
            }
        }
    }

    private void OnEnvironmentCreated(int errorCode, nint environmentPointer)
    {
        _environmentOptions = null;
        _environmentHandler = null;

        if (errorCode < 0 || environmentPointer == 0)
        {
            Log.Error($"webview: environment creation failed with 0x{errorCode:X8}");
            return;
        }

        if (_disposed)
        {
            Log.Info("webview: environment arrived after the surface was closed, discarding it");
            return;
        }

        _environment = ComHandle<ICoreWebView2Environment>.Borrow(environmentPointer);
        if (_environment is null)
        {
            Log.Error("webview: the created environment does not answer to the environment interface");
            return;
        }

        Log.Info($"webview: environment created, browser version {ReadBrowserVersion() ?? "unknown"}");

        _controllerHandler = new ControllerCompletedHandler(OnControllerCreated);
        var callback = CreateCallback(_controllerHandler, WebViewIid.ControllerCompletedHandler);
        if (callback == 0)
        {
            Log.Error("webview: could not expose the controller callback to the browser");
            return;
        }

        try
        {
            var hr = _environment.Target.CreateCoreWebView2Controller(_parentWindow, callback);
            if (hr < 0)
            {
                Log.Error($"webview: CreateCoreWebView2Controller returned 0x{hr:X8}");
            }
        }
        finally
        {
            Marshal.Release(callback);
        }
    }

    private void OnControllerCreated(int errorCode, nint controllerPointer)
    {
        _controllerHandler = null;

        if (errorCode < 0 || controllerPointer == 0)
        {
            Log.Error($"webview: controller creation failed with 0x{errorCode:X8}");
            return;
        }

        if (_disposed)
        {
            // The window is already gone. Take the controller only to shut it down: leaving it
            // alive leaves browser processes parented to a destroyed window.
            using var orphan = ComHandle<ICoreWebView2Controller>.Borrow(controllerPointer);
            orphan?.Target.Close();
            Log.Info("webview: controller arrived after the surface was closed, closed it");
            return;
        }

        _controller = ComHandle<ICoreWebView2Controller>.Borrow(controllerPointer);
        if (_controller is null)
        {
            Log.Error("webview: the created controller does not answer to the controller interface");
            return;
        }

        // A fresh controller has accepted nothing yet, whatever an earlier one was told.
        _appliedBounds = null;

        Log.Info("webview: controller created");

        // The browser's own idle colour, shown wherever the renderer has nothing newer: behind
        // a loading page and in the fringe of a resize. Its default is white, and a white flash
        // through a dark editor reads as a defect on its own. Asked for by interface revision,
        // and skipped without complaint on a runtime old enough to lack it.
        if (Marshal.QueryInterface(controllerPointer, in WebViewIid.Controller2, out var controller2Pointer) >= 0
            && controller2Pointer != 0)
        {
            using var controller2 = ComHandle<ICoreWebView2Controller2>.Own(controller2Pointer);
            controller2?.Target.PutDefaultBackgroundColor(
                new WebViewColor { A = 255, R = 0x1E, G = 0x1E, B = 0x1E });
            Log.Verbose("webview: idle background set to the theme ground");
        }

        SetBounds(_bounds);

        // Before the page loads, so it is laid out once at the developer's size and not at the
        // default and then again.
        _appliedZoomFactor = 1;
        SetZoomFactor(_zoomFactor);

        // Held invisible until the page reports ready. A controller shown now is the
        // compositor's blank rectangle for as long as the page takes to arrive; the overlay's
        // loader owns those pixels instead, and Reveal retires it.
        _controller.Target.PutIsVisible(0);

        if (_controller.Target.GetCoreWebView2(out var viewPointer) < 0 || viewPointer == 0)
        {
            Log.Error("webview: the controller exposed no content surface");
            return;
        }

        _webView = ComHandle<ICoreWebView2>.Own(viewPointer);
        if (_webView is null)
        {
            Log.Error("webview: the content surface does not answer to the view interface");
            return;
        }

        ApplyBrowserSettings();

        // The later revision is asked for once and kept. A runtime that predates it refuses the
        // query, which is not a failure: the shell document still renders, and the two things that
        // interface carries are the two things the shell document does not use.
        _view = _webView.As<ICoreWebView2_3>(WebViewIid.WebView3);
        if (_view is null)
        {
            Log.Warn(
                "webview: this runtime is older than the folder mapping and the message channel, " +
                "so the editor bundle cannot be served and the page cannot talk to the shim");
        }

        SubscribeNavigationCompleted();
        SubscribeWebMessageReceived();
        SubscribeAcceleratorKeyPressed();
        Navigate();
    }

    /// <summary>
    /// Makes the browser visible. Held back until the page says ready, so the first thing seen
    /// over the pane is the styled surface rather than a blank coming into being.
    /// </summary>
    public void Reveal()
    {
        _controller?.Target.PutIsVisible(1);
    }

    /// <summary>
    /// Takes the browser's own reflexes off the editor's keys. At their defaults the browser
    /// answers Ctrl+R with a reload of the page - a VBA developer's Project Explorer key - Ctrl+P
    /// with a print preview, Ctrl+Shift+I with its DevTools, and Ctrl+wheel or Ctrl+plus with a
    /// zoom of the whole surface; none of which the native editor does and none of which this
    /// surface asked for (found auditing the keys behind #90, 2026-10-09). The accelerator event
    /// this shim listens on is raised regardless; only the browser's own handling stops. DevTools
    /// stay on in dev builds, where the protocol port exposes them anyway.
    /// </summary>
    private void ApplyBrowserSettings()
    {
        var view = _webView;
        if (view is null)
        {
            return;
        }

        if (view.Target.GetSettings(out var settingsPointer) < 0 || settingsPointer == 0)
        {
            Log.Warn("webview: the settings would not answer, so the browser keeps its own keys");
            return;
        }

        try
        {
            if (Marshal.QueryInterface(settingsPointer, in WebViewIid.Settings3, out var settings3Pointer) < 0
                || settings3Pointer == 0)
            {
                Log.Warn("webview: this runtime predates the accelerator switch, so the browser keeps its own keys");
                return;
            }

            using var settings = ComHandle<ICoreWebView2Settings3>.Own(settings3Pointer);
            if (settings is null)
            {
                return;
            }

            settings.Target.PutAreBrowserAcceleratorKeysEnabled(0);
            settings.Target.PutIsZoomControlEnabled(0);
#if DEBUG
            const string devTools = "DevTools stay on for the dev build";
#else
            settings.Target.PutAreDevToolsEnabled(0);
            const string devTools = "DevTools are off";
#endif
            settings.Target.GetAreBrowserAcceleratorKeysEnabled(out var accelerators);
            settings.Target.GetIsZoomControlEnabled(out var zoom);
            Log.Info($"webview: browser accelerator keys {(accelerators == 0 ? "off" : "STILL ON")}, "
                + $"zoom control {(zoom == 0 ? "off" : "STILL ON")}, {devTools}");
        }
        finally
        {
            Marshal.Release(settingsPointer);
        }
    }

    /// <summary>
    /// Subscribes to accelerator keys. This is on the controller rather than the content surface,
    /// because it is about the browser's place in the host's keyboard handling rather than about
    /// the document.
    /// </summary>
    private void SubscribeAcceleratorKeyPressed()
    {
        var controller = _controller;
        if (controller is null)
        {
            return;
        }

        _acceleratorHandler = new AcceleratorKeyPressedHandler(OnAcceleratorKeyPressed);
        var callback = CreateCallback(_acceleratorHandler, WebViewIid.AcceleratorKeyPressedHandler);
        if (callback == 0)
        {
            Log.Error("webview: could not expose the accelerator callback to the browser");
            return;
        }

        try
        {
            var hr = controller.Target.AddAcceleratorKeyPressed(callback, out _acceleratorKeyPressedToken);
            if (hr < 0)
            {
                Log.Error($"webview: add_AcceleratorKeyPressed returned 0x{hr:X8}");
            }
        }
        finally
        {
            Marshal.Release(callback);
        }
    }

    private void OnAcceleratorKeyPressed(nint sender, nint argsPointer)
    {
        var handler = AcceleratorPressed;
        if (handler is null)
        {
            return;
        }

        using var args = ComHandle<ICoreWebView2AcceleratorKeyPressedEventArgs>.Borrow(argsPointer);
        if (args is null)
        {
            return;
        }

        // Key down only. Every key raises this twice, and acting on both runs the command twice.
        if (args.Target.GetKeyEventKind(out var kind) < 0 || kind != KeyEventKind.KeyDown)
        {
            return;
        }

        if (args.Target.GetVirtualKey(out var key) < 0)
        {
            return;
        }

        if (handler(key))
        {
            args.Target.PutHandled(1);
        }
    }

    private void SubscribeNavigationCompleted()
    {
        var view = _webView;
        if (view is null)
        {
            return;
        }

        _navigationHandler = new NavigationCompletedHandler(OnNavigationCompleted);
        var callback = CreateCallback(_navigationHandler, WebViewIid.NavigationCompletedHandler);
        if (callback == 0)
        {
            return;
        }

        try
        {
            view.Target.AddNavigationCompleted(callback, out _navigationCompletedToken);
        }
        finally
        {
            Marshal.Release(callback);
        }
    }

    /// <summary>
    /// Subscribes to messages from the page. The event sits past the point the first revision of
    /// the view interface is declared to, so this needs the later one and does nothing without it.
    /// </summary>
    private void SubscribeWebMessageReceived()
    {
        var view = _view;
        if (view is null)
        {
            return;
        }

        _messageHandler = new WebMessageReceivedHandler(OnWebMessageReceived);
        var callback = CreateCallback(_messageHandler, WebViewIid.WebMessageReceivedHandler);
        if (callback == 0)
        {
            Log.Error("webview: could not expose the message callback to the browser");
            return;
        }

        try
        {
            var hr = view.Target.AddWebMessageReceived(callback, out _webMessageReceivedToken);
            if (hr < 0)
            {
                Log.Error($"webview: add_WebMessageReceived returned 0x{hr:X8}");
                return;
            }

            Log.Info("webview: listening for messages from the page");
        }
        finally
        {
            // The browser holds its own reference for as long as the subscription lasts.
            Marshal.Release(callback);
        }
    }

    /// <summary>
    /// Sends the surface to the editing bundle.
    ///
    /// There is one document. An earlier version chose between this and a diagnostic page by
    /// looking at what happened to be on disk, and once both existed it put the wrong one in the
    /// wrong window; the failure presented as a rendering fault rather than as a wrong document.
    /// A surface with nothing to show is a broken install, and it says so in the log rather than
    /// rendering something that looks deliberate.
    /// </summary>
    private void Navigate()
    {
        if (_view is null)
        {
            Log.Error("webview: this runtime is older than the folder mapping, so nothing can be served");
            return;
        }

        var directory = ShimModule.SharedDirectory;
        if (directory is null)
        {
            Log.Error("webview: the shim could not locate its own directory, so the bundle cannot be found");
            return;
        }

        var entry = WebViewPaths.EditorEntryDocument(directory);
        if (!File.Exists(entry))
        {
            Log.Error($"webview: no editor bundle at {entry}, so there is nothing to show");
            return;
        }

        // Loopback first: the folder mapping brokers every byte through the browser's host
        // pipe at about two megabytes a second, which billed two seconds of every start-up to
        // fetching a bundle that sits on local disk. A socket to 127.0.0.1 serves the same
        // bytes in tens of milliseconds. The mapping remains the fallback below, because a
        // slow editor beats no editor.
        _pageServer ??= LoopbackPageServer.Start(WebViewPaths.EditorContentRoot(directory));
        if (_pageServer is not null && NavigateToUrl($"{_pageServer.BaseUrl}/index.html{_entryQuery}"))
        {
            return;
        }

        _pageServer?.Dispose();
        _pageServer = null;

        // The mapping has to be in place before the navigation, not after: the address only
        // resolves because of it.
        if (!SetContentRoot(WebViewPaths.EditorHostName, WebViewPaths.EditorContentRoot(directory)))
        {
            return;
        }

        if (!NavigateToUrl(WebViewPaths.EditorEntryUrl(WebViewPaths.EditorHostName) + _entryQuery))
        {
            // The mapping outlives a failed navigation and would shadow the host name for anything
            // that came later, so it is taken back rather than left behind.
            _view.Target.ClearVirtualHostNameToFolderMapping(WebViewPaths.EditorHostName);
        }
    }

    private void OnNavigationCompleted(nint sender, nint argsPointer)
    {
        using var args = ComHandle<ICoreWebView2NavigationCompletedEventArgs>.Borrow(argsPointer);
        if (args is null)
        {
            Log.Info("webview: navigated");
            return;
        }

        args.Target.GetIsSuccess(out var success);
        if (success != 0)
        {
            Log.Info("webview: navigated");
            return;
        }

        args.Target.GetWebErrorStatus(out var status);
        Log.Error($"webview: navigation failed with web error status {status}");
    }

    private void OnWebMessageReceived(nint sender, nint argsPointer)
    {
        using var args = ComHandle<ICoreWebView2WebMessageReceivedEventArgs>.Borrow(argsPointer);
        if (args is null)
        {
            Log.Error("webview: a page message arrived without arguments");
            return;
        }

        var message = ReadMessage(args.Target);
        if (message is null)
        {
            Log.Error("webview: a page message could not be read as text");
            return;
        }

        MessageTap.Record(DebugName, "toHost", message);

        var handler = MessageReceived;
        if (handler is null)
        {
            // Said once, not once per message: this runs on the host user interface thread and the
            // log is a file append. One line proves the channel works and nothing is listening yet;
            // the rest would only be the same line at whatever rate the page posts.
            if (!_reportedUnhandledMessage)
            {
                _reportedUnhandledMessage = true;
                Log.Info($"webview: the page is posting messages and nothing is listening, {message.Length} characters");
            }

            return;
        }

        handler(message);
    }

    /// <summary>
    /// Reads a message as text whichever way the page posted it. A posted string comes back from
    /// the first call; a posted object fails it and is only available as its JSON form.
    /// </summary>
    private static string? ReadMessage(ICoreWebView2WebMessageReceivedEventArgs args)
    {
        if (args.TryGetWebMessageAsString(out var text) >= 0 && text != 0)
        {
            return TakeString(text);
        }

        return args.GetWebMessageAsJson(out var json) >= 0 && json != 0 ? TakeString(json) : null;
    }

    private string? ReadBrowserVersion()
    {
        var environment = _environment;
        return environment is not null
            && environment.Target.GetBrowserVersionString(out var text) >= 0
            && text != 0
            ? TakeString(text)
            : null;
    }

    /// <summary>
    /// Copies a string the browser returned and frees the original.
    ///
    /// Every string handed back through an out parameter here is allocated with the task allocator
    /// and owned by the caller. Nothing else frees it, and one leaked per message would be a leak
    /// for the life of the host process.
    /// </summary>
    private static string? TakeString(nint value)
    {
        try
        {
            return Marshal.PtrToStringUni(value);
        }
        finally
        {
            Marshal.FreeCoTaskMem(value);
        }
    }

    private static bool EnsureLoaderLoaded()
    {
        if (_loaderLoaded)
        {
            return true;
        }

        var directory = ShimModule.Directory;
        if (directory is null)
        {
            Log.Error("webview: the shim could not locate its own directory, so the loader cannot be found");
            return false;
        }

        var path = WebViewPaths.LoaderLibrary(directory);
        if (!File.Exists(path))
        {
            Log.Error($"webview: no loader library at {path}");
            return false;
        }

        // Loaded by full path and never freed. The search path the runtime would otherwise use
        // starts at the host executable's directory, which belongs to Office, not to us.
        if (!NativeLibrary.TryLoad(path, out _))
        {
            Log.Error($"webview: the loader library at {path} could not be loaded");
            return false;
        }

        _loaderLoaded = true;
        Log.Info($"webview: loader library loaded from {path}");
        return true;
    }

    /// <summary>
    /// Builds a callback object the browser can hold, and hands back the one reference we own.
    /// </summary>
    private static nint CreateCallback(object handler, in Guid interfaceId)
    {
        var unknown = ComRuntime.Wrappers.GetOrCreateComInterfaceForObject(handler, CreateComInterfaceFlags.None);
        try
        {
            return Marshal.QueryInterface(unknown, in interfaceId, out var callback) < 0 ? 0 : callback;
        }
        finally
        {
            Marshal.Release(unknown);
        }
    }

    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        MessageReceived = null;
        AcceleratorPressed = null;

        _pageServer?.Dispose();
        _pageServer = null;

        if (_controller is not null && _acceleratorKeyPressedToken.Value != 0)
        {
            _controller.Target.RemoveAcceleratorKeyPressed(_acceleratorKeyPressedToken);
            _acceleratorKeyPressedToken = default;
        }

        // Subscriptions come off first, while the objects they were made against are still alive.
        var view = _webView;
        if (view is not null && _navigationCompletedToken.Value != 0)
        {
            view.Target.RemoveNavigationCompleted(_navigationCompletedToken);
            _navigationCompletedToken = default;
        }

        if (_view is not null && _webMessageReceivedToken.Value != 0)
        {
            _view.Target.RemoveWebMessageReceived(_webMessageReceivedToken);
            _webMessageReceivedToken = default;
        }

        // Closing the controller is what actually tears down the browser processes. Releasing the
        // references alone would leave them running until the host exits.
        _controller?.Target.Close();

        // Its own reference, taken by the query that produced it, and released here exactly once.
        _view?.Dispose();
        _view = null;

        _webView?.Dispose();
        _webView = null;

        _controller?.Dispose();
        _controller = null;

        _environment?.Dispose();
        _environment = null;

        _environmentOptions = null;
        _environmentHandler = null;
        _controllerHandler = null;
        _navigationHandler = null;
        _messageHandler = null;
        _acceleratorHandler = null;

        // A surface torn down with script calls in flight will never see them complete, so the
        // handlers that would have un-rooted themselves go here with the rest.
        _pendingScripts.Clear();
    }
}

/// <summary>Which half of a keystroke the browser is reporting.</summary>
internal static class KeyEventKind
{
    public const int KeyDown = 0;
    public const int KeyUp = 1;
    public const int SystemKeyDown = 2;
    public const int SystemKeyUp = 3;
}

/// <summary>
/// The options an environment is created with, which the loader reads through the getters.
///
/// Everything but the browser arguments answers what the SDK's own options class answers by
/// default (WebView2EnvironmentOptions.h in the package the loader comes from), so passing these
/// changes nothing else about the environment: no language, the SDK's own compatible runtime
/// version, no single sign-on. Strings go out the way that class sends them, as a CoTaskMemAlloc
/// copy the caller frees.
/// </summary>
[GeneratedComClass]
internal sealed partial class EnvironmentOptions : ICoreWebView2EnvironmentOptions
{
    /// <summary>
    /// CORE_WEBVIEW_TARGET_PRODUCT_VERSION in WebView2EnvironmentOptions.h of Microsoft.Web.WebView2
    /// 1.0.2792.45, which is what the SDK's own class answers until told otherwise. It moves with
    /// that package's version in the project file.
    /// </summary>
    private const string SdkTargetVersion = "129.0.2792.45";

    private string? _arguments;
    private string? _language;
    private string? _targetVersion = SdkTargetVersion;
    private int _singleSignOn;

    public EnvironmentOptions(string arguments) => _arguments = arguments;

    public int GetAdditionalBrowserArguments(out nint value) => Copy(_arguments, out value);

    public int PutAdditionalBrowserArguments(nint value)
    {
        _arguments = Marshal.PtrToStringUni(value);
        return HResult.Ok;
    }

    public int GetLanguage(out nint value) => Copy(_language, out value);

    public int PutLanguage(nint value)
    {
        _language = Marshal.PtrToStringUni(value);
        return HResult.Ok;
    }

    public int GetTargetCompatibleBrowserVersion(out nint value) => Copy(_targetVersion, out value);

    public int PutTargetCompatibleBrowserVersion(nint value)
    {
        _targetVersion = Marshal.PtrToStringUni(value);
        return HResult.Ok;
    }

    public int GetAllowSingleSignOnUsingOSPrimaryAccount(out int allow)
    {
        allow = _singleSignOn;
        return HResult.Ok;
    }

    public int PutAllowSingleSignOnUsingOSPrimaryAccount(int allow)
    {
        _singleSignOn = allow;
        return HResult.Ok;
    }

    /// <summary>A property the caller will free: null stays null, as the SDK's class leaves it.</summary>
    private static int Copy(string? text, out nint value)
    {
        value = text is null ? 0 : Marshal.StringToCoTaskMemUni(text);
        return HResult.Ok;
    }
}

/// <summary>Receives the environment once the loader has created it.</summary>
[GeneratedComClass]
internal sealed partial class EnvironmentCompletedHandler : ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler
{
    private readonly Action<int, nint> _completed;

    public EnvironmentCompletedHandler(Action<int, nint> completed) => _completed = completed;

    public int Invoke(int errorCode, nint createdEnvironment)
    {
        try
        {
            _completed(errorCode, createdEnvironment);
        }
        catch (Exception ex)
        {
            Log.Error("webview: the environment callback failed", ex);
        }

        return HResult.Ok;
    }
}

/// <summary>Receives the controller once the environment has created it.</summary>
[GeneratedComClass]
internal sealed partial class ControllerCompletedHandler : ICoreWebView2CreateCoreWebView2ControllerCompletedHandler
{
    private readonly Action<int, nint> _completed;

    public ControllerCompletedHandler(Action<int, nint> completed) => _completed = completed;

    public int Invoke(int errorCode, nint createdController)
    {
        try
        {
            _completed(errorCode, createdController);
        }
        catch (Exception ex)
        {
            Log.Error("webview: the controller callback failed", ex);
        }

        return HResult.Ok;
    }
}

/// <summary>Receives the JSON result of a script the xlide api ran in the page.</summary>
[GeneratedComClass]
internal sealed partial class ExecuteScriptCompletedHandler : ICoreWebView2ExecuteScriptCompletedHandler
{
    private readonly Action<int, string> _completed;

    public ExecuteScriptCompletedHandler(Action<int, string> completed) => _completed = completed;

    public int Invoke(int errorCode, string resultObjectAsJson)
    {
        try
        {
            _completed(errorCode, resultObjectAsJson ?? string.Empty);
        }
        catch (Exception ex)
        {
            Log.Error("webview: the script callback failed", ex);
        }

        return HResult.Ok;
    }
}

/// <summary>Reports the outcome of each navigation.</summary>
[GeneratedComClass]
internal sealed partial class NavigationCompletedHandler : ICoreWebView2NavigationCompletedEventHandler
{
    private readonly Action<nint, nint> _completed;

    public NavigationCompletedHandler(Action<nint, nint> completed) => _completed = completed;

    public int Invoke(nint sender, nint args)
    {
        try
        {
            _completed(sender, args);
        }
        catch (Exception ex)
        {
            Log.Error("webview: the navigation callback failed", ex);
        }

        return HResult.Ok;
    }
}

/// <summary>Delivers each accelerator key before the page sees it.</summary>
[GeneratedComClass]
internal sealed partial class AcceleratorKeyPressedHandler : ICoreWebView2AcceleratorKeyPressedEventHandler
{
    private readonly Action<nint, nint> _pressed;

    public AcceleratorKeyPressedHandler(Action<nint, nint> pressed) => _pressed = pressed;

    public int Invoke(nint sender, nint args)
    {
        try
        {
            _pressed(sender, args);
        }
        catch (Exception ex)
        {
            Log.Error("webview: the accelerator callback failed", ex);
        }

        return HResult.Ok;
    }
}

/// <summary>
/// Delivers each message the page posts. The browser calls this on the host user interface thread
/// and treats a failure as the page's problem, so the exception never gets past here.
/// </summary>
[GeneratedComClass]
internal sealed partial class WebMessageReceivedHandler : ICoreWebView2WebMessageReceivedEventHandler
{
    private readonly Action<nint, nint> _received;

    public WebMessageReceivedHandler(Action<nint, nint> received) => _received = received;

    public int Invoke(nint sender, nint args)
    {
        try
        {
            _received(sender, args);
        }
        catch (Exception ex)
        {
            Log.Error("webview: the message callback failed", ex);
        }

        return HResult.Ok;
    }
}
