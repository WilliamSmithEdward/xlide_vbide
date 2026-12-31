using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// Temporary escape hatch between the XLIDE editing surface and the native VBE, plus a floating
/// native Immediate window toggle that remembers its screen bounds (#464).
/// </summary>
internal sealed partial class AddInSession
{
    private const int ImmediateWindowType = 5;
    private const string NativeImmediateBoundsKey = "nativeImmediateBounds";
    private volatile bool _nativeVbeMode;
    private volatile bool _nativeImmediateOpen;
    private bool _nativeImmediateWasDocked;
    private nint _nativeImmediateHwnd;
    private NativeReturnBanner? _nativeReturnBanner;

    /// <summary>
    /// Checks whether the floating native Immediate window is still visible on screen. If the
    /// developer closed it via its own red X button, clears state, hides the XLIDE banner, and
    /// re-syncs the Immediate reader so XLIDE's Immediate pane immediately resumes working.
    /// </summary>
    private bool SyncNativeImmediateState()
    {
        if (!_nativeImmediateOpen)
        {
            return false;
        }

        if (
            _nativeImmediateHwnd != 0
            && (!Win32.IsWindow(_nativeImmediateHwnd) || !Win32.IsWindowVisible(_nativeImmediateHwnd))
            && (_frame == 0 || Win32.IsWindowVisible(_frame))
        )
        {
            RestoreNativeImmediateDockByLookup(ensureHidden: true);
            _nativeImmediateOpen = false;
            _nativeImmediateHwnd = 0;
            ReattachImmediateReaderAfterNativeClose();
            _editorSurface?.SetNativeImmediateOpen(false);
            Log.Info("native immediate: detected window closed by user; resumed XLIDE Immediate pane");
            return false;
        }

        return true;
    }

    private void ReattachImmediateReaderAfterNativeClose()
    {
        try
        {
            var handle = _immediateCaption is { Length: > 0 } caption
                ? CodePaneTracker.FindImmediateWindowByCaption(caption)
                : 0;

            if (handle != 0)
            {
                AttachImmediateReader(handle, resetBaseline: true);
                return;
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"native immediate: reattach probe failed ({ex.GetType().Name})");
        }

        if (_immediateReader is null)
        {
            EnsureImmediateReaderAttached(resetBaseline: true);
            return;
        }

        _immediateReader.Reset();
    }

    /// <summary>Temporarily hides the XLIDE surface and restores the native VBE frame and chrome.</summary>
    private void EnterNativeVbeMode()
    {
        if (_nativeVbeMode || _immediateReader is { IsEvaluating: true })
        {
            return;
        }

        // Before handing control to the native VBE while paused, commit any deferred Edit-and-Continue
        // edits so native code windows show the current buffer; if a structural edit requires Reset,
        // keep XLIDE visible and ask rather than hiding unapplied code (#607).
        if ((_inBreak || EffectiveProjectMode() == BreakMode) && _editorSurface?.HasPendingEdits == true)
        {
            if (!TryCommitDeferredBreakEdits(out var blockingModule, out var blockingProject, out var blockingReason))
            {
                _editorSurface.ConfirmBreakEdit(
                    blockingModule ?? _editorSurface.Module ?? "module",
                    blockingProject,
                    blockingReason,
                    followUp: "native"
                );
                return;
            }
        }

        _nativeVbeMode = true;
        FormDesignService.NativeVbeActive = true;
        ClearBreakEditCaches();

        if (_codePanes is not null)
        {
            _codePanes.SuppressToolbox = false;
        }

        if (_nativeImmediateOpen)
        {
            SaveNativeImmediateBounds();
            RestoreNativeImmediateDockByLookup();
            _nativeImmediateOpen = false;
            _nativeImmediateHwnd = 0;
            _editorSurface?.SetNativeImmediateOpen(false);
        }

        _editorSurface?.Follow(default, visible: false);
        _browserPalette?.Hide();

        // Release UIA COM handles against VBE's Immediate window before handing control back
        // to the native VBE, alongside stopping ghost readers (#548, #551).
        DetachImmediateReader();

        // Stop ghost readers and restore native Locals and Watches palettes back to opaque,
        // on-screen windows before showing native chrome so View -> Locals / Watch Window work
        // normally in native VBE mode (#548).
        _ghostReaders?.Dispose();
        _ghostReaders = null;
        RestoreLocalsPalette();
        RestoreWatchPalette();

        SetNativeChromeBands(visible: true);
        ShowNativeChromeForToggle();

        _nativeReturnBanner ??= new NativeReturnBanner { ReturnRequested = ExitNativeVbeMode };
        _nativeReturnBanner.SetLabel(
            HostText("ui.vbide.native.returnToXlide", "Return to XLIDE"),
            Core.Editor.HostLocalizer.IsRtl(_settings.EffectiveLanguage)
        );
        _nativeReturnBanner.Follow(_frame, visible: _frame != 0 && Win32.IsWindowVisible(_frame));
        Log.Info("native toggle: switched to native VBE");
    }

    /// <summary>Returns from the temporary native VBE view back to the XLIDE surface.</summary>
    private void ExitNativeVbeMode()
    {
        if (!_nativeVbeMode)
        {
            return;
        }

        var fgBeforeExit = Win32.GetForegroundWindow();
        var restoreForeground = _frame != 0 && fgBeforeExit == _frame;

        _nativeVbeMode = false;
        FormDesignService.NativeVbeActive = false;
        ClearBreakEditCaches();

        if (_codePanes is not null)
        {
            _codePanes.SuppressToolbox = true;
        }

        _nativeReturnBanner?.Hide();

        // Sync any native UserForm edits back into open XLIDE designer tabs and invalidate cached
        // form control members before hiding native UserForm designer windows and the Toolbox (#591).
        CheckDesignerTabsForOutsideEdits(now: true);
        HideNativeDesignersAndToolbox();
        FormDesignService.InvalidateControlMembers();
        _analysis?.Reanalyse();

        // Re-hide native windows and toolbars that XLIDE replaces (respecting _nativeImmediateOpen),
        // then re-ghost Locals and Watches and resume the background reader (#548).
        _windowsHidden = false;
        HideReplacedWindows();
        HideNativeToolbars();

        PrepareLocalsGhost();
        PrepareWatchGhost();
        _ghostReaders?.Dispose();
        _ghostReaders = GhostReaderThread.Start(_localsPalette, _watchPalette, NotifyGhostReadingUpdated);

        if (_inBreak)
        {
            _breakStop.NoteReturnedFromNativeVbe();
            _ghostReaders?.SetLocalsEnabled(true);
            _ghostReaders?.RequestRead();
        }

        else if (EffectiveProjectMode() == DesignMode)
        {
            _ghostReaders?.SetLocalsEnabled(false);
            _ghostReaders?.RequestRead();
        }

        RefreshSurfacePlacement();
        InvalidateWorkbookSavedCache();
        PublishProjects();
        ResyncFromModule();
        PublishModules();
        PublishProperties();
        SyncNativeImmediateState();

        if (!_nativeImmediateOpen)
        {
            ReattachImmediateReaderAfterNativeClose();
        }

        // Re-ghosting the off-screen Locals/Watch palettes above can leave the invisible Watch
        // palette as the foreground window; hand foreground back to the editor frame so XLIDE
        // immediately receives F5/F8 and keyboard input upon returning from Native VBE Mode.
        var fgAfterExit = Win32.GetForegroundWindow();

        if (
            _frame != 0
            && Win32.IsWindowVisible(_frame)
            && (restoreForeground
                || (fgAfterExit != 0 && (fgAfterExit == _localsPalette || fgAfterExit == _watchPalette)))
        )
        {
            Win32.SetForegroundWindow(_frame);
        }

        ScheduleReclaimStolenFocus();
        Log.Info("native toggle: returned to XLIDE");
    }

    private void ToggleNativeVbeMode()
    {
        if (_nativeVbeMode)
        {
            ExitNativeVbeMode();
        }

        else
        {
            EnterNativeVbeMode();
        }
    }

    /// <summary>
    /// Shows the remembered native VBE windows and toolbars for a temporary switch without
    /// consuming or marking <see cref="_nativeLayout"/> restored.
    /// </summary>
    private void ShowNativeChromeForToggle()
    {
        var layout = _nativeLayout;

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;
            var targets = layout is { Windows.Length: > 0 }
                ? layout.Windows
                : [NativeLayout.ProjectExplorer, NativeLayout.Properties, ImmediateWindowType];

            for (var i = 1; i <= count; i++)
            {
                try
                {
                    using var window = windows!.GetItem(i);
                    var type = window?.GetInt32("Type") ?? -1;

                    if (window is not null && targets.Contains(type))
                    {
                        window.SetBool("Visible", true);
                    }
                }

                catch (Exception ex)
                {
                    Log.Verbose($"native toggle: window {i} could not be shown ({ex.GetType().Name})");
                }
            }
        }

        catch (Exception ex)
        {
            Log.Info($"native toggle: native windows could not be shown ({ex.GetType().Name})");
        }

        try
        {
            using var bars = _editor.GetObject("CommandBars");
            var toolbars = layout is { Toolbars.Length: > 0 } ? layout.Toolbars : ["Standard"];

            foreach (var name in toolbars)
            {
                try
                {
                    using var bar = bars?.GetItem(name);
                    bar?.SetBool("Visible", true);
                }

                catch (Exception ex)
                {
                    Log.Verbose($"native toggle: toolbar '{name}' could not be shown ({ex.GetType().Name})");
                }
            }
        }

        catch (Exception ex)
        {
            Log.Info($"native toggle: native toolbars could not be shown ({ex.GetType().Name})");
        }
    }

    /// <summary>
    /// Toggles the native VBE Immediate window in a floating window while keeping XLIDE active,
    /// remembering its screen position and size across toggles (#464).
    /// </summary>
    private void ToggleNativeImmediate(bool? show = null)
    {
        if (_immediateReader is { IsEvaluating: true })
        {
            return;
        }

        var wantShow = show ?? !_nativeImmediateOpen;

        if (show.HasValue && wantShow == _nativeImmediateOpen)
        {
            return;
        }

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;
            DispatchObject? immediate = null;

            for (var i = 1; i <= count; i++)
            {
                var candidate = windows!.GetItem(i);

                if (candidate is not null && candidate.GetInt32("Type") == ImmediateWindowType)
                {
                    immediate = candidate;
                    break;
                }

                candidate?.Dispose();
            }

            if (immediate is null)
            {
                Log.Info("native immediate: VBE Immediate window not found");
                return;
            }

            using (immediate)
            {
                var caption = immediate.GetString("Caption") ?? string.Empty;
                // If the developer closed the floating Immediate window via its own X button,
                // treat the next toggle as a request to open it rather than requiring two clicks.
                var currentlyVisible = _nativeImmediateOpen && immediate.GetBool("Visible");
                var effectiveWantShow = show ?? !currentlyVisible;

                if (effectiveWantShow == currentlyVisible)
                {
                    _nativeImmediateOpen = currentlyVisible;
                    return;
                }

                if (effectiveWantShow)
                {
                    if (caption.Length > 0)
                    {
                        _immediateCaption = caption;
                    }

                    // Detach and dispose XLIDE's UIA text-pattern reader BEFORE showing and
                    // undocking the native Immediate window so no in-process UIA COM handles
                    // remain attached while the developer types and runs statements in it (#551).
                    DetachImmediateReader();

                    // Must make visible FIRST before reading LinkedWindowFrame; a hidden VBE tool
                    // window does not expose its frame to LinkedWindows.Remove (same sequence as
                    // PrepareGhostPalette).
                    immediate.SetBool("Visible", true);

                    try
                    {
                        using var frame = immediate.GetObject("LinkedWindowFrame");

                        if (frame is not null)
                        {
                            using var linked = frame.GetObject("LinkedWindows");

                            if (linked is not null)
                            {
                                linked.InvokeWithObject("Remove", immediate);
                                _nativeImmediateWasDocked = true;
                            }
                        }
                    }

                    catch (Exception ex)
                    {
                        Log.Verbose(
                            $"native immediate: could not undock ({ex.GetType().Name}); may already be floating"
                        );
                    }

                    // Re-read caption after floating and ensure it sits on screen above XLIDE.
                    caption = immediate.GetString("Caption") ?? caption;
                    _nativeImmediateOpen = true;

                    var hwnd = caption.Length > 0 ? CodePaneTracker.FindTopLevelByCaption(caption) : 0;
                    _nativeImmediateHwnd = hwnd;

                    if (hwnd != 0)
                    {
                        if (!RestoreNativeImmediateBounds(hwnd))
                        {
                            PositionDefaultNativeImmediate(hwnd);
                        }

                        const uint swpShowWindow = 0x0040;
                        Win32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, Win32.SwpNoMove | Win32.SwpNoSize | swpShowWindow);
                        Win32.SetForegroundWindow(hwnd);
                    }

                    else
                    {
                        Log.Info($"native immediate: floating HWND not found for '{caption}'");
                    }

                    try
                    {
                        immediate.Invoke("SetFocus");
                    }

                    catch (Exception)
                    {
                        // Best effort: SetForegroundWindow above already activated the floating palette.
                    }

                    _editorSurface?.SetNativeImmediateOpen(true);
                    Log.Info($"native immediate: opened floating Immediate window (hwnd=0x{hwnd:X})");
                }

                else
                {
                    SaveNativeImmediateBounds(caption);
                    RestoreNativeImmediateDock(immediate);
                    immediate.SetBool("Visible", false);
                    _nativeImmediateOpen = false;
                    _nativeImmediateHwnd = 0;
                    ReattachImmediateReaderAfterNativeClose();
                    _editorSurface?.SetNativeImmediateOpen(false);
                    Log.Info("native immediate: hid floating Immediate window");
                }
            }
        }

        catch (Exception ex)
        {
            Log.Error("native immediate: toggle failed", ex);
        }
    }

    /// <summary>
    /// Saves bounds and hides the popped-out floating native Immediate window when XLIDE unloads
    /// so it is never left orphaned on the desktop after disconnecting or closing Excel.
    /// </summary>
    private void CloseNativeImmediateOnStop()
    {
        if (!_nativeImmediateOpen)
        {
            return;
        }

        SaveNativeImmediateBounds();

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);

                if (window is not null && window.GetInt32("Type") == ImmediateWindowType)
                {
                    RestoreNativeImmediateDock(window);
                    window.SetBool("Visible", false);
                    break;
                }
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"native immediate: hide on stop failed ({ex.GetType().Name})");
        }

        _nativeImmediateOpen = false;
        _nativeImmediateHwnd = 0;
    }

    /// <summary>
    /// Re-attaches the native Immediate window back into <c>VBE.MainWindow.LinkedWindows</c> if
    /// XLIDE undocked it for pop-out mode, so closing the pop-out, switching to native VBE, or
    /// unloading XLIDE returns it to the native VBE frame instead of leaving it floating.
    /// </summary>
    private void RestoreNativeImmediateDock(DispatchObject immediate)
    {
        if (!_nativeImmediateWasDocked)
        {
            return;
        }

        _nativeImmediateWasDocked = false;

        try
        {
            using var mainWindow = _editor.GetObject("MainWindow");
            using var linked = mainWindow?.GetObject("LinkedWindows");
            linked?.InvokeWithObject("Add", immediate);
            Log.Info("native immediate: re-docked Immediate window into native VBE frame");
        }

        catch (Exception ex)
        {
            Log.Verbose($"native immediate: re-dock skipped ({ex.GetType().Name})");
        }
    }

    private void RestoreNativeImmediateDockByLookup(bool ensureHidden = false)
    {
        if (!_nativeImmediateWasDocked && !ensureHidden)
        {
            return;
        }

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);

                if (window is not null && window.GetInt32("Type") == ImmediateWindowType)
                {
                    RestoreNativeImmediateDock(window);

                    if (ensureHidden)
                    {
                        window.SetBool("Visible", false);
                    }

                    return;
                }
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"native immediate: lookup for re-dock failed ({ex.GetType().Name})");
        }
    }

    private unsafe void SaveNativeImmediateBounds(string? knownCaption = null)
    {
        if (!_nativeImmediateOpen)
        {
            return;
        }

        try
        {
            var caption = knownCaption;

            if (string.IsNullOrEmpty(caption))
            {
                using var windows = _editor.GetObject("Windows");
                var count = windows?.GetInt32("Count") ?? 0;

                for (var i = 1; i <= count; i++)
                {
                    using var window = windows!.GetItem(i);

                    if (window is not null && window.GetInt32("Type") == ImmediateWindowType)
                    {
                        caption = window.GetString("Caption");
                        break;
                    }
                }
            }

            if (string.IsNullOrEmpty(caption))
            {
                return;
            }

            var hwnd = CodePaneTracker.FindTopLevelByCaption(caption);

            if (hwnd == 0 || !Win32.IsWindowVisible(hwnd))
            {
                return;
            }

            Rect rect = default;

            if (Win32.GetWindowRect(hwnd, &rect))
            {
                var width = rect.Right - rect.Left;
                var height = rect.Bottom - rect.Top;

                if (width >= 120 && height >= 60)
                {
                    UserPreferences.WriteValue(
                        UserStateStore.UiFile,
                        NativeImmediateBoundsKey,
                        $"\"{rect.Left},{rect.Top},{width},{height}\""
                    );
                }
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"native immediate: could not save bounds ({ex.GetType().Name})");
        }
    }

    private static bool RestoreNativeImmediateBounds(nint hwnd)
    {
        try
        {
            var saved = UserPreferences
                .ReadValue(UserStateStore.UiFile, NativeImmediateBoundsKey)
                ?.Trim()
                .Trim('"');

            if (string.IsNullOrWhiteSpace(saved))
            {
                return false;
            }

            var parts = saved.Split(',');

            if (
                parts.Length == 4
                && int.TryParse(parts[0], out var left)
                && int.TryParse(parts[1], out var top)
                && int.TryParse(parts[2], out var width)
                && int.TryParse(parts[3], out var height)
                && width >= 120
                && width <= 4000
                && height >= 60
                && height <= 3000
            )
            {
                Win32.SetWindowPos(hwnd, 0, left, top, width, height, Win32.SwpNoZOrder | Win32.SwpNoActivate);
                return true;
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"native immediate: could not restore bounds ({ex.GetType().Name})");
        }

        return false;
    }

    private unsafe void PositionDefaultNativeImmediate(nint hwnd)
    {
        if (_frame == 0)
        {
            return;
        }

        Rect frameRect = default;

        if (!Win32.GetWindowRect(_frame, &frameRect))
        {
            return;
        }

        var width = Math.Clamp((frameRect.Right - frameRect.Left) / 2, 360, 760);
        var height = Math.Clamp((frameRect.Bottom - frameRect.Top) / 3, 200, 360);
        var left = Math.Max(frameRect.Left + 24, frameRect.Right - width - 32);
        var top = Math.Max(frameRect.Top + 64, frameRect.Bottom - height - 36);
        Win32.SetWindowPos(hwnd, 0, left, top, width, height, Win32.SwpNoZOrder | Win32.SwpNoActivate);
    }

    /// <summary>
    /// Hides any native UserForm designer windows and Toolbox frames left visible when returning
    /// from temporary native VBE mode back to XLIDE (#591).
    /// </summary>
    private void HideNativeDesignersAndToolbox()
    {
        if (IsDesignerAccessBlocked(ignoreRecentLaunch: true))
        {
            return;
        }

        const int designerWindowType = 1;

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                try
                {
                    using var window = windows!.GetItem(i);
                    var type = window?.GetInt32("Type") ?? -1;

                    if (
                        window is not null && type is designerWindowType or NativeLayout.Toolbox
                        && window.GetBool("Visible")
                    )
                    {
                        window.SetBool("Visible", false);

                        if (type == NativeLayout.Toolbox)
                        {
                            NativeToolbox.NotePutDown();
                        }
                    }
                }

                catch (Exception ex)
                {
                    Log.Verbose(
                        $"native toggle: designer/toolbox window {i} could not be hidden ({ex.GetType().Name})"
                    );
                }
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"native toggle: native designers could not be swept ({ex.GetType().Name})");
        }

        CodePaneTracker.HideVisibleMiniFrames("native-return");
    }

    private void DisposeNativeToggle()
    {
        SaveNativeImmediateBounds();
        _nativeReturnBanner?.Dispose();
        _nativeReturnBanner = null;
        _nativeVbeMode = false;
        FormDesignService.NativeVbeActive = false;
        ClearBreakEditCaches();

        if (_codePanes is not null)
        {
            _codePanes.SuppressToolbox = false;
        }

        _nativeImmediateOpen = false;
        _nativeImmediateHwnd = 0;
    }
}
