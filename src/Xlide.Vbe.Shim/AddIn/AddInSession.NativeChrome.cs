using System.Runtime.InteropServices;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.AddIn;

internal sealed partial class AddInSession
{
    ///
    /// Closed rather than covered. The editor hides a tool window on request and a hidden window
    /// cannot be uncovered by anything the editor does afterwards, which is the failure mode that
    /// covering them would have: the editor raises its own windows on all sorts of occasions and
    /// wins every one of those races. Closing them also gives the document area their space, which
    /// is what the surface is measured against.
    ///
    /// The objects stay alive and the project is untouched, so anything reading them keeps working.
    /// Only the windows for panels that exist in the surface are closed; a native window with no
    /// replacement is left alone, because taking it away would remove the feature rather than
    /// restyle it.
    /// </summary>
    private void HideReplacedWindows()
    {
        if (_windowsHidden)
        {
            return;
        }

        _windowsHidden = true;

        // The project explorer and the Immediate window have surface replacements. The properties
        // window does not need its native form; it is closed for the dock space it occupies, and
        // the menu route opens ours. The Object Browser (2) is put away too: the editor
        // remembers it open across sessions, and a remembered one reappeared blank at start-up
        // (2026-08-05). The Locals and Watch windows are NOT hidden here: both become ghost
        // palettes a moment later - the editor only feeds a window with a paintable surface
        // (lessons 25 and 29), and hiding one removes the feature rather than restyling it.
        const int immediateWindow = 5;
        ReadOnlySpan<int> replaced = [immediateWindow, 2, 6, 7];

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);

                if (window is null || !replaced.Contains(window.GetInt32("Type")))
                {
                    continue;
                }

                if (window.GetInt32("Type") != immediateWindow)
                {
                    if (window.GetBool("Visible"))
                    {
                        window.SetBool("Visible", false);
                        Log.Info($"window: closed the editor's own '{window.GetString("Caption")}'");
                    }

                    continue;
                }

                if (!_nativeImmediateOpen)
                {
                    HideImmediateWindow(window);
                }
            }
        }

        catch (Exception ex)
        {
            Log.Error("window: the replaced windows could not be closed", ex);
        }
    }

    /// <summary>
    /// The ghost palettes' reading thread, started once both palettes are prepared. It owns the
    /// Locals and Watches readers; the host thread asks it to read and looks at what landed.
    /// </summary>
    private GhostReaderThread? _ghostReaders;

    /// <summary>The floated Locals palette, its original extended styles kept for restoration.</summary>
    private nint _localsPalette;
    private long _localsPaletteExStyle;

    /// <summary>The floated Watches palette, its original extended styles kept for restoration.</summary>
    private nint _watchPalette;
    private long _watchPaletteExStyle;

    /// <summary>The native window kinds this product ghosts, as the object model numbers them.</summary>
    private const int WatchWindowType = 3;
    private const int LocalsWindowType = 4;
    private const int GhostParkCoordinate = -20000;
    private const int GhostParkThreshold = -10000;

    /// <summary>
    /// Turns a native panel window into an invisible data engine: floated through the object
    /// model, ghosted, parked off screen, and read by handle.
    ///
    /// The editor only feeds an ON-SCREEN window (lesson 25), but "on screen" turned out to mean
    /// "has a paintable surface". A LAYERED window renders into its own surface regardless of
    /// occlusion or position, so a floated palette with WS_EX_LAYERED at alpha zero, parked far
    /// off the virtual screen, is fed faithfully through every break and step while being
    /// impossible to see, click, or discover. Probed 2026-08-04: the counter tracked 1 through 4
    /// across steps at alpha 1, at alpha 0, and at -20000,-20000. The themed panel renders what
    /// the reader reads; nothing native is ever visible.
    ///
    /// Floating uses LinkedWindows.Remove on the window's own linked frame, pure object model.
    /// If any step refuses, the ghost is skipped, and the police pass hides the docked native
    /// window: the canvas stays pure and the panel sits idle.
    ///
    /// ONE ROUTINE FOR BOTH PANELS. Locals and Watches were prepared by two copies of this that
    /// differed in a window number and a word in the log, and the copy had already lost every
    /// comment above (2026-08-09). The reader is not created here either way: it lives on the
    /// ghost reading thread, which starts once both palettes are prepared.
    /// </summary>
    private bool PrepareGhostPalette(int windowType, string name, ref nint palette, ref long exStyle)
    {
        if (palette != 0 && Win32.IsWindow(palette))
        {
            return true;
        }

        palette = 0;
        exStyle = 0;

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);

                if (window is null || window.GetInt32("Type") != windowType)
                {
                    continue;
                }

                window.SetBool("Visible", true);

                // Undocked; a window already floating answers Remove with an error worth nothing.
                try
                {
                    using var frame = window.GetObject("LinkedWindowFrame");
                    using var linked = frame?.GetObject("LinkedWindows");
                    linked?.InvokeWithObject("Remove", window);
                }

                catch (Exception ex)
                {
                    Log.Verbose(
                        $"{name}: the palette would not undock ({ex.GetType().Name}); it may already be floating"
                    );
                }

                // Give expanded Locals a useful invisible viewport. The native palette may
                // clip rows below its window even though the overlay has room to show them.
                try
                {
                    window.SetInt32("Left", 300);
                    window.SetInt32("Top", 300);
                    window.SetInt32("Width", 450);
                    window.SetInt32("Height", 900);
                }

                catch (Exception ex)
                {
                    Log.Verbose($"{name}: the palette would not be placed ({ex.GetType().Name})");
                }

                var caption = window.GetString("Caption");
                var found = caption is { Length: > 0 } ? CodePaneTracker.FindTopLevelByCaption(caption) : 0;

                if (found == 0)
                {
                    Log.Info($"{name}: the floated palette was not found; the native window stays");
                    return false;
                }

                palette = found;
                exStyle = Win32.GetWindowLongPtr(found, Win32.GwlExStyle);
                Win32.SetWindowLongPtr(
                    found,
                    Win32.GwlExStyle,
                    (nint)(exStyle | Win32.WsExLayered | Win32.WsExTransparent | Win32.WsExNoActivate)
                );
                Win32.SetLayeredWindowAttributes(found, 0, 0, Win32.LwaAlpha);
                // SWP_NOSENDCHANGING bypasses VBE7's VBFloatingPalette WM_WINDOWPOSCHANGING clamp,
                // which otherwise forces negative coordinates back onto (0,0) of the visible monitor.
                // Leaving ghost palettes on-screen lets Windows DWM replace them with opaque
                // "Watches (Not Responding)" / "Locals (Not Responding)" Ghost windows during any
                // host-thread stall (#580).
                Win32.SetWindowPos(
                    found,
                    0,
                    GhostParkCoordinate,
                    GhostParkCoordinate,
                    0,
                    0,
                    Win32.SwpNoSize | Win32.SwpNoZOrder | Win32.SwpNoActivate | Win32.SwpNoSendChanging
                );

                Log.Verbose($"{name}: palette {found:X} floated and ghosted");
                return true;
            }
        }

        catch (Exception ex)
        {
            Log.Info($"{name}: the ghost could not be prepared ({ex.GetType().Name}: {ex.Message})");
        }

        return false;
    }

    /// <summary>
    /// Ensures both ghosted VBE palettes remain parked off-screen. VBE7 repositions and clamps
    /// owned <c>VBFloatingPalette</c> windows back onto the visible monitor when the VBE main
    /// frame transitions from hidden to visible or reactivates, so checking their screen rect on
    /// placement and poll ticks prevents Windows DWM from replacing them with opaque
    /// "(Not Responding)" Ghost windows over the editor (#580).
    /// </summary>
    private unsafe void KeepGhostPalettesOffScreen()
    {
        if (_nativeVbeMode)
        {
            return;
        }

        KeepGhostPaletteOffScreen(_localsPalette, "locals");
        KeepGhostPaletteOffScreen(_watchPalette, "watch");

        if (IsGhostPaletteWindow(Win32.GetForegroundWindow()))
        {
            ScheduleReclaimStolenFocus();
        }
    }

    private static unsafe void KeepGhostPaletteOffScreen(nint palette, string name)
    {
        if (palette == 0 || !Win32.IsWindow(palette))
        {
            return;
        }

        Rect rect;

        if (!Win32.GetWindowRect(palette, &rect) || (rect.Left <= GhostParkThreshold && rect.Top <= GhostParkThreshold))
        {
            return;
        }

        Win32.SetWindowPos(
            palette,
            0,
            GhostParkCoordinate,
            GhostParkCoordinate,
            0,
            0,
            Win32.SwpNoSize | Win32.SwpNoZOrder | Win32.SwpNoActivate | Win32.SwpNoSendChanging
        );
        Log.Verbose($"{name}: re-parked ghost palette {palette:X} off-screen (was {rect.Left},{rect.Top})");
    }

    /// <summary>
    /// Gives a palette back to the native editor: opaque, its styles restored, on screen, and
    /// hidden until someone asks for it. A stopped session or temporary native VBE toggle must
    /// leave a usable, visible window (#548).
    /// </summary>
    private unsafe void RestoreGhostPalette(int windowType, string name, ref nint palette, long exStyle)
    {
        if (palette == 0)
        {
            return;
        }

        try
        {
            var restoreX = 300;
            var restoreY = 300;

            if (_frame != 0 && Win32.IsWindow(_frame))
            {
                Rect frameRect;

                if (Win32.GetWindowRect(_frame, &frameRect))
                {
                    restoreX = Math.Max(0, frameRect.Left + 60);
                    restoreY = Math.Max(0, frameRect.Top + 120);
                }
            }

            if (Win32.IsWindow(palette))
            {
                Win32.SetLayeredWindowAttributes(palette, 0, 255, Win32.LwaAlpha);
                Win32.SetWindowLongPtr(palette, Win32.GwlExStyle, (nint)exStyle);
                Win32.SetWindowPos(
                    palette,
                    0,
                    restoreX,
                    restoreY,
                    480,
                    320,
                    Win32.SwpNoZOrder | Win32.SwpNoActivate | Win32.SwpFrameChanged
                );
            }

            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);

                if (window is not null && window.GetInt32("Type") == windowType)
                {
                    try
                    {
                        window.SetInt32("Left", restoreX);
                        window.SetInt32("Top", restoreY);
                        window.SetInt32("Width", 480);
                        window.SetInt32("Height", 320);
                    }

                    catch (Exception ex)
                    {
                        Log.Verbose($"{name}: restored palette bounds could not be synced ({ex.GetType().Name})");
                    }

                    window.SetBool("Visible", false);
                }
            }
        }

        catch (Exception ex)
        {
            Log.Info($"{name}: the palette could not be restored ({ex.GetType().Name})");
        }

        palette = 0;
    }

    private void PrepareLocalsGhost() =>
        PrepareGhostPalette(LocalsWindowType, "locals", ref _localsPalette, ref _localsPaletteExStyle);

    private void PrepareWatchGhost() =>
        PrepareGhostPalette(WatchWindowType, "watch", ref _watchPalette, ref _watchPaletteExStyle);

    private void RestoreLocalsPalette() =>
        RestoreGhostPalette(LocalsWindowType, "locals", ref _localsPalette, _localsPaletteExStyle);

    private void RestoreWatchPalette() =>
        RestoreGhostPalette(WatchWindowType, "watch", ref _watchPalette, _watchPaletteExStyle);

    /// <summary>
    /// Hides every native toolbar, docked or floating, which the surface's toolbar and menus
    /// replace.
    ///
    /// Hidden only because everything on them is somewhere else now: each button is a menu
    /// command, the menus are all on the surface's bar, and every run and step command keeps the
    /// key it always had. The toggles that would bring the bars back are suppressed from the
    /// surface's View menu, so a hidden bar stays hidden. A docked bar left visible would claim
    /// rows the surface covers - since it stopped retreating for chrome, that is a toolbar on
    /// screen that cannot be pressed.
    ///
    /// Floating bars go too (#111). They float above the surface and can be pressed, but what
    /// they press acts on the native pane underneath it: the Edit bar's Toggle Bookmark set a
    /// bookmark the surface never showed (2026-10-15), and the bar's other buttons answer to
    /// that same hidden pane. The menu bar object stays, because its commands back
    /// the surface's own menus, and so do context menus.
    /// </summary>
    private void HideNativeToolbars()
    {
        const int menuBarType = 1;
        const int popup = 5;

        try
        {
            using var bars = _editor.GetObject("CommandBars");
            var count = bars?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var bar = bars!.GetItem(i);

                if (bar is null || !bar.GetBool("Visible") || bar.GetInt32("Type") == menuBarType)
                {
                    continue;
                }

                var position = bar.GetInt32("Position");

                if (position == popup)
                {
                    continue;
                }

                bar.SetBool("Visible", false);
                Log.Info($"window: hid the editor's '{bar.GetString("Name")}' toolbar (position {position})");
            }
        }

        catch (Exception ex)
        {
            Log.Info($"window: the editor's toolbars could not be hidden ({ex.GetType().Name})");
        }
    }

    /*
     * Frame colours, as the compositor wants them: one byte each of blue, green and red, in that
     * order, which is the reverse of how they are written everywhere else. They match the surface's
     * dark theme so the window is one thing rather than a dark document in a pale frame.
     */
    private static readonly int BorderColour = 0x002D2D2D;
    private static readonly int CaptionColour = 0x001E1E1E;
    private static readonly int CaptionTextColour = 0x00D4D4D4;

    // The light surface's (#114): its white ground, its text, and its pane border.
    private static readonly int LightBorderColour = 0x00D9D4D4;
    private static readonly int LightCaptionColour = 0x00FFFFFF;
    private static readonly int LightCaptionTextColour = 0x001F1B1B;

    /// <summary>The page's last word on which theme it is showing; null until it has said.</summary>
    private bool? _pageShowsLight;

    /// <summary>
    /// Its name for that theme: "light", "dark" or a color theme's id (#265). The frames need
    /// only light or dark; the Object Browser's page is told the name, so it shows the same one.
    /// </summary>
    private string? _pageShowsTheme;

    /// <summary>
    /// A color theme's ground as the compositor wants it, for the caption; null under light and
    /// dark, which have their own above.
    /// </summary>
    private int? _pageGround;

    /// <summary>"#rrggbb" as blue, green, red; null for anything else.</summary>
    private static int? CompositorColour(string? hex)
    {
        if (
            hex is not { Length: 7 }
            || hex[0] != '#'
            || !int.TryParse(
                hex.AsSpan(1),
                System.Globalization.NumberStyles.HexNumber,
                System.Globalization.CultureInfo.InvariantCulture,
                out var rgb
            )
        )
        {
            return null;
        }

        return ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | ((rgb >> 16) & 0xFF);
    }

    /// <summary>
    /// Whether the frames should be light: what the page last reported, or before it has, what the
    /// setting says - with "system" read from Windows' app mode, as the page reads it.
    /// </summary>
    private bool FramesLight() =>
        _pageShowsLight
            ?? _settings.Theme switch
            {
                "light" => true,
                "system" or ProductSettings.ContrastFollowsWindows => WindowsAppsUseLightTheme(),
                var theme when ProductSettings.LightColorThemes.Contains(theme, StringComparer.Ordinal) => true,
                // Dark, and every other dark color theme (#265, #510).
                _ => false
            };

    private static bool WindowsAppsUseLightTheme()
    {
        try
        {
            using var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(
                @"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
            );
            return key?.GetValue("AppsUseLightTheme") is int value && value != 0;
        }

        catch (Exception ex)
        {
            Log.Info($"window: Windows' app mode could not be read ({ex.GetType().Name}); dark");
            return false;
        }
    }

    /// <summary>
    /// The page switched theme - the setting changed, or Windows did under "system" - so every
    /// frame the add-in dresses follows it.
    /// </summary>
    private void OnPageThemeShown(bool light, string? theme, string? ground)
    {
        if (_pageShowsLight == light && string.Equals(_pageShowsTheme, theme, StringComparison.Ordinal))
        {
            return;
        }

        _pageShowsLight = light;
        _pageShowsTheme = theme;
        _pageGround = light ? null : CompositorColour(ground);

        if (_frame != 0)
        {
            DressTitleBar(_frame, light, _pageGround);
            _hostChrome?.Apply();
        }

        if (_browserPalette is not null)
        {
            DressTitleBar(_browserPalette.Handle, light, _pageGround);
            _browserPalette.ShowTheme(light, theme, _settings.EffectiveLanguage);
        }
    }

    /// <summary>
    /// Asks the system to draw the editor's title bar in the surface's theme, dark or light.
    ///
    /// The title bar is drawn by the desktop compositor, not by the editor, so nothing the editor
    /// or this add-in paints can reach it. The compositor will draw it dark on request, and that
    /// request is the only way to change it.
    ///
    /// The attribute was renumbered once, before it was documented. Both numbers are tried because
    /// which one works depends on the build of Windows rather than on anything observable here.
    /// </summary>
    private static void DressTitleBar(nint frame, bool light, int? ground = null)
    {
        if (light)
        {
            DressLightTitleBar(frame);
            return;
        }

        var dark = 1;

        if (Win32.DwmSetWindowAttribute(frame, Win32.UseDarkTitleBar, in dark, sizeof(int)) < 0)
        {
            Win32.DwmSetWindowAttribute(frame, Win32.UseDarkTitleBarLegacy, in dark, sizeof(int));
        }

        // The border and the caption are drawn by the compositor too, and dark mode alone leaves
        // the border light: a pale rectangle around an otherwise dark window. Colours are given
        // explicitly so the frame matches the surface rather than approximately matching it.
        // These are refused on Windows versions that predate them, which is why nothing checks.
        Win32.DwmSetWindowAttribute(frame, Win32.BorderColor, in BorderColour, sizeof(int));
        // A color theme's caption is its own ground (#265), so the window stays one thing.
        var caption = ground ?? CaptionColour;
        Win32.DwmSetWindowAttribute(frame, Win32.CaptionColor, in caption, sizeof(int));
        Win32.DwmSetWindowAttribute(frame, Win32.CaptionTextColor, in CaptionTextColour, sizeof(int));

        // The frame is redrawn only when it is told something about it changed.
        Win32.SetWindowPos(
            frame,
            0,
            0,
            0,
            0,
            0,
            Win32.SwpNoMove | Win32.SwpNoSize | Win32.SwpNoZOrder | Win32.SwpNoActivate | Win32.SwpFrameChanged
        );

        Log.Info("window: asked for a dark title bar");
    }

    /// <summary>
    /// The light frame: dark mode off, and the light surface's own colours, given explicitly for
    /// the reason the dark ones are - so the frame is the surface's rather than whatever accent
    /// colour Windows would choose for a title bar.
    /// </summary>
    private static void DressLightTitleBar(nint frame)
    {
        var dark = 0;

        if (Win32.DwmSetWindowAttribute(frame, Win32.UseDarkTitleBar, in dark, sizeof(int)) < 0)
        {
            Win32.DwmSetWindowAttribute(frame, Win32.UseDarkTitleBarLegacy, in dark, sizeof(int));
        }

        Win32.DwmSetWindowAttribute(frame, Win32.BorderColor, in LightBorderColour, sizeof(int));
        Win32.DwmSetWindowAttribute(frame, Win32.CaptionColor, in LightCaptionColour, sizeof(int));
        Win32.DwmSetWindowAttribute(frame, Win32.CaptionTextColor, in LightCaptionTextColour, sizeof(int));

        Win32.SetWindowPos(
            frame,
            0,
            0,
            0,
            0,
            0,
            Win32.SwpNoMove | Win32.SwpNoSize | Win32.SwpNoZOrder | Win32.SwpNoActivate | Win32.SwpFrameChanged
        );

        Log.Info("window: asked for a light title bar");
    }

    /// <summary>
    /// Closes the Immediate window and remembers which window it was.
    ///
    /// It is shown first, deliberately. Its class is shared with the code panes and with the Locals
    /// and Watch windows and its caption is localised, so the only thing that identifies it is
    /// which window stops being visible when it is closed. That comparison needs it to have been
    /// visible, and the editor reports it as visible before it has created it.
    ///
    /// The window survives being hidden, keeping its handle and its contents, which is what makes
    /// Debug.Print readable afterwards.
    /// </summary>
    private void HideImmediateWindow(DispatchObject window, bool resetBaseline = true)
    {
        window.SetBool("Visible", true);

        // The identification that survives timing: the object model names the window's
        // localised caption, and the handle carries the same caption, visible or not. The old
        // way - diffing which pane stopped being visible across the hide - lost whenever the
        // hide had not yet reached the window list, and answered "0 windows changed"; that is
        // a hidden Immediate whose Debug.Print output nothing can mirror. The caption is kept
        // so a failed attachment can be retried when the first evaluation actually needs it.
        _immediateCaption = window.GetString("Caption");
        var handle = _immediateCaption is { Length: > 0 } caption
            ? CodePaneTracker.FindImmediateWindowByCaption(caption)
            : 0;

        var before = handle == 0 ? CodePaneTracker.VisiblePanes() : null;

        window.SetBool("Visible", false);
        Log.Info($"window: closed the editor's own '{_immediateCaption}'");

        if (handle == 0 && before is not null)
        {
            // The old diff as the fallback for a host where the caption read nothing.
            before.ExceptWith(CodePaneTracker.VisiblePanes());

            if (before.Count == 1)
            {
                handle = before.First();
            }

            else
            {
                Log.Info($"immediate: {before.Count} windows changed when it closed, cannot tell which it is");
            }
        }

        AttachImmediateReader(handle, resetBaseline);
    }

    /// <summary>The Immediate window's localised caption, kept so attachment can be retried.</summary>
    private string? _immediateCaption;
}
