using System.Runtime.InteropServices;
using System.Runtime.InteropServices.Marshalling;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Sync;

namespace Xlide.Vbe.Shim.AddIn;

internal sealed partial class AddInSession
{
    /// <summary>
    /// Whether the surface is meant to be on screen right now. A recomputed placement must not
    /// show a surface the session decided to hide because no pane is visible.
    /// </summary>
    private bool _surfaceShown;
    private bool _focusReclaimScheduled;
    private long _lastFocusReclaimAtMs;
    private nint _lastFocusReclaimedFrom;
    private int _consecutiveFocusReclaimRetries;

    /// <summary>
    /// Records that Win32 keyboard focus legitimately entered XLIDE's WebView2 overlay so any
    /// subsequent native VBE focus steal (for example rapid <c>F5</c>/<c>F8</c> stepping) can be
    /// reclaimed immediately without waiting for cooldown.
    /// </summary>
    private void NoteSurfaceFocusConfirmed()
    {
        _lastFocusReclaimAtMs = 0;
        _lastFocusReclaimedFrom = 0;
        _consecutiveFocusReclaimRetries = 0;
        _editorSurface?.CancelFocusReclaimRetry();
    }

    private long _holdGhostFocusReclaimUntilMs;

    /// <summary>
    /// Ensures VBE7's thread-local focus and active child window do not remain on an off-screen
    /// ghosted Locals/Watches floating palette after a synthetic expander click when VBE is running
    /// in the background, without calling <c>SetForegroundWindow</c> (#638).
    /// </summary>
    private unsafe void ReleaseGhostPaletteThreadFocus()
    {
        if (_stopped || _nativeVbeMode)
        {
            return;
        }

        Win32.GuiThreadInfo gui = default;
        gui.Size = (uint)sizeof(Win32.GuiThreadInfo);
        var hasGui = Win32.GetGUIThreadInfo(0, &gui);
        var focused = hasGui && gui.HwndFocus != 0 ? gui.HwndFocus : Win32.GetFocus();
        var active = hasGui ? gui.HwndActive : 0;

        if (!IsGhostPaletteWindow(focused) && !IsGhostPaletteWindow(active))
        {
            return;
        }

        try
        {
            using var pane = _editor.GetObject("ActiveCodePane");
            pane?.Invoke("Show");
        }

        catch
        {
            // Best-effort native pane activation underneath the covering surface.
        }

        if (_surfaceShown && _editorSurface is { IsReady: true, SurfaceWindow: var surfaceWindow and not 0 })
        {
            _ = Win32.SetFocus(surfaceWindow);
        }
    }

    /// <summary>
    /// Returns true when <paramref name="hwnd"/> is one of XLIDE's invisible off-screen ghosted
    /// <c>VBFloatingPalette</c> windows (Locals or Watches) or a child control inside one. VBE7
    /// programmatically activates the Watches floating palette when confirming Add Watch or Edit
    /// Watch, which otherwise traps foreground and keyboard focus off-screen until the user clicks
    /// back into XLIDE.
    /// </summary>
    private bool IsGhostPaletteWindow(nint hwnd) =>
        hwnd != 0
            && ((_localsPalette != 0 && (hwnd == _localsPalette || Win32.IsChild(_localsPalette, hwnd)))
                || (_watchPalette != 0 && (hwnd == _watchPalette || Win32.IsChild(_watchPalette, hwnd))));

    /// <summary>
    /// Reacts to <c>EVENT_OBJECT_FOCUS</c> inside the host process: resets reclaim cooldown when
    /// focus enters XLIDE's WebView2 overlay, and schedules immediate focus reclamation when VBE7
    /// moves keyboard focus onto the covered native frame, a hidden child pane (<c>VbaWindow</c>,
    /// <c>MDIClient</c>), or an invisible off-screen ghost palette while XLIDE is covering the canvas.
    /// </summary>
    private void OnProcessFocusMoved(nint focusedWindow)
    {
        if (focusedWindow == 0 || _stopped)
        {
            return;
        }

        var surfaceWindow = _editorSurface?.SurfaceWindow ?? 0;

        if (surfaceWindow != 0 && (focusedWindow == surfaceWindow || Win32.IsChild(surfaceWindow, focusedWindow)))
        {
            NoteSurfaceFocusConfirmed();
            return;
        }

        if (
            (_frame != 0 && (focusedWindow == _frame || Win32.IsChild(_frame, focusedWindow)))
            || IsGhostPaletteWindow(focusedWindow)
        )
        {
            ScheduleReclaimStolenFocus();
        }
    }

    /// <summary>
    /// Queues a coalesced host-thread pass to return Win32 keyboard focus to XLIDE's WebView2
    /// surface if VBE7 stole focus onto a covered native window. Never called synchronously inside
    /// a WinEvent hook or frame subclass callback so WebView2 COM calls never re-enter VBE7's
    /// window procedure.
    /// </summary>
    private void ScheduleReclaimStolenFocus()
    {
        if (
            _stopped
            || _nativeVbeMode
            || !_surfaceShown
            || _focusReclaimScheduled
            || Environment.TickCount64 < _holdGhostFocusReclaimUntilMs
        )
        {
            return;
        }

        var surface = _editorSurface;

        if (surface is not { IsReady: true })
        {
            return;
        }

        _focusReclaimScheduled = true;

        if (!surface.RunOnHostThread(() =>
            {
                _focusReclaimScheduled = false;
                ReclaimStolenFocusIfNeeded();
            }))
        {
            _focusReclaimScheduled = false;
        }
    }

    /// <summary>
    /// Returns Win32 keyboard focus to XLIDE's WebView2 surface when VBE7 has focused the covered
    /// frame, a covered native child (such as <c>VbaWindow</c> on entering Break Mode, stepping,
    /// leaving Break Mode, or returning from a native modal dialog), or an off-screen ghosted
    /// floating palette (such as Watches after Add Watch). Leaves modal dialogs, UserForms,
    /// system menus, resize drags, Native VBE Mode, and already-focused WebView2 controls untouched.
    /// </summary>
    private unsafe void ReclaimStolenFocusIfNeeded()
    {
        if (Environment.TickCount64 < _holdGhostFocusReclaimUntilMs)
        {
            return;
        }

        var surface = _editorSurface;
        var surfaceWindow = surface?.SurfaceWindow ?? 0;
        var frame = _frame;

        if (surface is null || surfaceWindow == 0 || frame == 0)
        {
            return;
        }

        Win32.GuiThreadInfo gui = default;
        gui.Size = (uint)sizeof(Win32.GuiThreadInfo);
        var hasGui = Win32.GetGUIThreadInfo(0, &gui);
        var inMenuOrMoveSize = hasGui
            && ((gui.Flags
                & (Win32.GuiInMoveSize | Win32.GuiInMenuMode | Win32.GuiSystemMenuMode | Win32.GuiPopupMenuMode))
                != 0
                || gui.HwndMenuOwner != 0
                || gui.HwndMoveSize != 0);
        var focused = hasGui && gui.HwndFocus != 0 ? gui.HwndFocus : Win32.GetFocus();

        var focusInsideOverlay = focused != 0 && (focused == surfaceWindow || Win32.IsChild(surfaceWindow, focused));

        if (focusInsideOverlay)
        {
            NoteSurfaceFocusConfirmed();
            return;
        }

        var foreground = Win32.GetForegroundWindow();
        var foregroundOnGhostPalette = IsGhostPaletteWindow(foreground);
        var focusTrappedInFrame = focused == 0
            || focused == frame
            || Win32.IsChild(frame, focused)
            || IsGhostPaletteWindow(focused)
            || foregroundOnGhostPalette;
        var trackedSource = focused != 0 ? focused : foreground;
        var nowMs = Environment.TickCount64;
        var snapshot = new Core.Editor.FocusReclaimSnapshot(
            Stopped: _stopped,
            NativeVbeMode: _nativeVbeMode,
            SurfaceShown: _surfaceShown,
            SurfaceReady: surface.IsReady,
            FrameVisible: Win32.IsWindowVisible(frame),
            FrameEnabled: Win32.IsWindowEnabled(frame),
            FrameIsForeground: foreground == frame,
            NativeUnlockActive: _nativeExplorerUnlockProject is not null,
            NativeImmediateOpen: _nativeImmediateOpen,
            SelectingCallStackFrame: _selectingCallStackFrame,
            ProbingCallStack: CallStackReader.IsProbing,
            ImmediateEvaluating: _immediateReader is { IsEvaluating: true },
            CodePanesHeld: _codePanes is { IsHeld: true },
            DesignerRunStanding: _designerRunStanding is not null,
            InBreak: _inBreak,
            InMenuOrMoveSize: inMenuOrMoveSize,
            FocusInsideOverlay: false,
            FocusTrappedInFrame: focusTrappedInFrame,
            FocusedWindow: trackedSource,
            NowMs: nowMs,
            LastReclaimAtMs: _lastFocusReclaimAtMs,
            LastReclaimedFrom: _lastFocusReclaimedFrom,
            ForegroundOnGhostPalette: foregroundOnGhostPalette
        );

        var decision = Core.Editor.FocusReclaimPolicy.Evaluate(
            in snapshot,
            _consecutiveFocusReclaimRetries,
            out var retryDelayMs
        );

        if (decision == Core.Editor.FocusReclaimDecision.RetryAfterCooldown)
        {
            var delayMs = (uint)Math.Clamp(
                retryDelayMs,
                10,
                Core.Editor.FocusReclaimPolicy.RepeatStolenWindowCooldownMs
            );
            surface.ArmFocusReclaimRetry(delayMs);
            Log.Verbose(
                $"focus: deferring repeat reclaim from {Win32.ReadClassName(trackedSource)} {trackedSource:X} "
                    + $"for {delayMs}ms (retry {_consecutiveFocusReclaimRetries + 1}/{Core.Editor.FocusReclaimPolicy.MaxConsecutiveSameWindowRetries})"
            );
            return;
        }

        if (decision != Core.Editor.FocusReclaimDecision.ReclaimNow)
        {
            surface.CancelFocusReclaimRetry();

            if (
                !_stopped
                && !_nativeVbeMode
                && _surfaceShown
                && surface.IsReady
                && !inMenuOrMoveSize
                && (IsGhostPaletteWindow(focused) || (hasGui && IsGhostPaletteWindow(gui.HwndActive)))
            )
            {
                // VBE is in the background while a ghost palette expander click left thread-local
                // focus on the off-screen palette. Move thread focus back without SetForegroundWindow
                // so the user's active desktop app is undisturbed and VBE7 does not eat StepInto (#638).
                ReleaseGhostPaletteThreadFocus();
            }

            return;
        }

        surface.CancelFocusReclaimRetry();
        _consecutiveFocusReclaimRetries = trackedSource == _lastFocusReclaimedFrom
            ? _consecutiveFocusReclaimRetries + 1
            : 0;
        _lastFocusReclaimAtMs = nowMs;
        _lastFocusReclaimedFrom = trackedSource;
        Log.Verbose(
            $"focus: reclaiming keyboard focus from {(foregroundOnGhostPalette ? "ghost palette" : "covered")} "
                + $"{Win32.ReadClassName(trackedSource)} {trackedSource:X} to surface"
        );

        if (foregroundOnGhostPalette)
        {
            Win32.SetForegroundWindow(frame);
        }

        surface.Focus();
    }

    /// <summary>
    /// Evaluates a <c>WM_KEYDOWN</c> message dequeued on VBE7's UI thread before
    /// <c>TranslateAccelerator</c> runs. Closes the sub-turn / cooldown race window where a fast
    /// <c>Ctrl+F</c>, <c>Ctrl+H</c>, <c>Ctrl+Z</c>, <c>Ctrl+Y</c>, or VBE accelerator reaches a
    /// covered native <c>VbaWindow</c> or frame instead of XLIDE's surface (#687).
    /// </summary>
    private unsafe bool OnCoveredNativeKeyDown(nint targetHwnd, uint virtualKey, nint lParam)
    {
        if (_stopped || _nativeVbeMode || !_surfaceShown)
        {
            return false;
        }

        var surface = _editorSurface;
        var surfaceWindow = surface?.SurfaceWindow ?? 0;
        var frame = _frame;

        if (surface is not { IsReady: true } || surfaceWindow == 0 || frame == 0)
        {
            return false;
        }

        // Fast path: keystrokes inside XLIDE's WebView2 overlay are handled by WebView2/Monaco.
        if (targetHwnd == surfaceWindow || Win32.IsChild(surfaceWindow, targetHwnd))
        {
            return false;
        }

        var targetTrappedInFrame = targetHwnd == frame || Win32.IsChild(frame, targetHwnd);
        var targetOnGhostPalette = IsGhostPaletteWindow(targetHwnd);

        if (!targetTrappedInFrame && !targetOnGhostPalette)
        {
            return false;
        }

        var alt = (Win32.GetKeyState(0x12 /* VK_MENU */) & Win32.KeyDownMask) != 0;

        if (alt)
        {
            return false;
        }

        var shift = (Win32.GetKeyState(Win32.VkShift) & Win32.KeyDownMask) != 0;
        var control = (Win32.GetKeyState(Win32.VkControl) & Win32.KeyDownMask) != 0;
        var isRepeat = (lParam & (1L << 30)) != 0;

        Win32.GuiThreadInfo gui = default;
        gui.Size = (uint)sizeof(Win32.GuiThreadInfo);
        var hasGui = Win32.GetGUIThreadInfo(0, &gui);
        var inMenuOrMoveSize = hasGui
            && ((gui.Flags
                & (Win32.GuiInMoveSize | Win32.GuiInMenuMode | Win32.GuiSystemMenuMode | Win32.GuiPopupMenuMode))
                != 0
                || gui.HwndMenuOwner != 0
                || gui.HwndMoveSize != 0);

        var foreground = Win32.GetForegroundWindow();
        var foregroundOnGhostPalette = IsGhostPaletteWindow(foreground);

        var surfaceCommand = VbeCommands.SurfaceCommandForKey(virtualKey, shift, control);
        var hostCommand = surfaceCommand is null ? VbeCommands.ForKey(virtualKey, shift, control) : 0;
        var effectiveSurfaceCommand = surfaceCommand
            ?? Core.Editor.CoveredNativeKeyPolicy.CoveredEditorCommandForKey(virtualKey, shift, control);
        var pressedChord = KeybindingChord.Format(virtualKey, shift, control, alt: false);
        var isRemappedOrClaimed = KeybindingChord.IsChordClaimed(pressedChord, _settings.EditorKeybindings)
            || (effectiveSurfaceCommand is not null
                && IsSurfaceCommandRemapped(effectiveSurfaceCommand, _settings.EditorKeybindings))
            || (hostCommand != 0 && IsHostCommandRemapped(hostCommand, _settings.EditorKeybindings));

        var snapshot = new Core.Editor.CoveredNativeKeySnapshot(
            Stopped: _stopped,
            NativeVbeMode: _nativeVbeMode,
            SurfaceShown: _surfaceShown,
            SurfaceReady: surface.IsReady,
            FrameVisible: Win32.IsWindowVisible(frame),
            FrameEnabled: Win32.IsWindowEnabled(frame),
            NativeUnlockActive: _nativeExplorerUnlockProject is not null,
            NativeImmediateOpen: _nativeImmediateOpen,
            SelectingCallStackFrame: _selectingCallStackFrame,
            ProbingCallStack: CallStackReader.IsProbing,
            ImmediateEvaluating: _immediateReader is { IsEvaluating: true },
            CodePanesHeld: _codePanes is { IsHeld: true },
            DesignerRunStanding: _designerRunStanding is not null,
            InBreak: _inBreak,
            InMenuOrMoveSize: inMenuOrMoveSize,
            TargetInsideOverlay: false,
            TargetTrappedInFrame: targetTrappedInFrame,
            TargetOnGhostPalette: targetOnGhostPalette,
            HotkeyRecording: _hotkeyRecording,
            VirtualKey: virtualKey,
            Control: control,
            Shift: shift,
            Alt: false,
            IsRepeat: isRepeat
        );

        var decision = Core.Editor.CoveredNativeKeyPolicy.Evaluate(
            in snapshot,
            surfaceCommand,
            hostCommand,
            isRemappedOrClaimed
        );

        if (decision.Action == Core.Editor.CoveredNativeKeyAction.PassThrough)
        {
            return false;
        }

        Log.Info(
            $"key guard: intercepted {pressedChord} on covered {Win32.ReadClassName(targetHwnd)} {targetHwnd:X} "
                + $"-> {decision.Action}"
                + (decision.SurfaceCommand is not null ? $" ({decision.SurfaceCommand})" : string.Empty)
                + (decision.HostCommand != 0 ? $" ({decision.HostCommand})" : string.Empty)
        );

        var restoreFrameForeground = foregroundOnGhostPalette;

        switch (decision.Action)
        {
            case Core.Editor.CoveredNativeKeyAction.RedirectSurfaceCommand when decision.SurfaceCommand is { } cmd:
                _ = surface.RunOnHostThread(() =>
                {
                    if (_stopped || _nativeVbeMode || !_surfaceShown)
                    {
                        return;
                    }

                    if (restoreFrameForeground && _frame != 0)
                    {
                        Win32.SetForegroundWindow(_frame);
                    }

                    surface.Focus();
                    surface.RunEditorCommand(cmd);
                });
                break;

            case Core.Editor.CoveredNativeKeyAction.RedirectHostCommand when decision.HostCommand != 0:
                {
                    var capturedCommand = decision.HostCommand;
                    _ = surface.RunOnHostThread(() =>
                    {
                        if (_stopped || _nativeVbeMode || !_surfaceShown)
                        {
                            return;
                        }

                        if (restoreFrameForeground && _frame != 0)
                        {
                            Win32.SetForegroundWindow(_frame);
                        }

                        surface.Focus();
                        var outcome = ExecuteEditorCommand(capturedCommand);

                        if (!outcome.Ran && capturedCommand == VbeCommands.Command.Compile && RefusalWords("compile", capturedCommand, outcome.Detail) is { } words)
                        {
                            _editorSurface?.Notify(words);
                        }
                    });
                    break;
                }

            default:
                ScheduleReclaimStolenFocus();
                break;
        }

        return true;
    }

    /// <summary>
    /// Where the surface goes inside the frame.
    ///
    /// Covering, it takes the frame's entire client area: the menu bar row included, because the
    /// surface draws its own menu bar backed by the same menus, and the document inset too, because
    /// the frame draws a pale line a pixel or two inside itself that no compositor attribute
    /// reaches. Anything less leaves native chrome showing through a themed product.
    ///
    /// Native tool windows do not shrink it: the canvas is purely xlide, and every native
    /// window is replaced, ghosted, floated, or policed away - because the
    /// old retreat to the document area handed the menu bar and toolbar rows back to the native
    /// editor every time one opened, and the product visibly reverted.
    ///
    /// While the page is still coming up, the loader takes the whole client area too, menu row
    /// included: a strip of native chrome over a branded splash reads as a defect, not as a menu.
    /// Only a loader that has stalled hands the menu row back, so a page that never arrives
    /// cannot keep every menu covered.
    /// </summary>
    private unsafe PixelRect SurfaceBounds(nint frame, nint documentArea, bool covering)
    {
        var document = ClientAreaIn(documentArea, frame);

        if (covering)
        {
            return FullClientBounds(frame, document);
        }

        if (_editorSurface is { IsReady: false } surface)
        {
            return surface.IsLoaderStalled ? BelowMenuBounds(frame, document) : FullClientBounds(frame, document);
        }

        return document;
    }

    private static unsafe PixelRect FullClientBounds(nint frame, PixelRect fallback)
    {
        Rect client;

        if (!Win32.GetClientRect(frame, &client))
        {
            return fallback;
        }

        return new PixelRect(0, 0, client.Right - client.Left, client.Bottom - client.Top);
    }

    /// <summary>
    /// The stalled loader's retreat: the client area below the native menu bar, which goes back
    /// to being usable while the loader explains itself. Falls back to the document area when
    /// the bar's height cannot be read.
    /// </summary>
    private unsafe PixelRect BelowMenuBounds(nint frame, PixelRect fallback)
    {
        Rect client;

        if (!Win32.GetClientRect(frame, &client))
        {
            return fallback;
        }

        var menuBottom = MenuBarHeight();
        var height = client.Bottom - client.Top;

        if (menuBottom <= 0 || menuBottom >= height)
        {
            return fallback;
        }

        // A PixelRect is edges, not origin-and-size: the fourth value is the bottom edge, which
        // is the client's own. Passing a height here left a menu-bar-sized band of native frame
        // below the loader, invisible in every other rectangle because their tops are zero.
        return new PixelRect(0, menuBottom, client.Right - client.Left, height);
    }

    /// <summary>The native menu bar's height in pixels, or zero when it cannot be read.</summary>
    private int MenuBarHeight()
    {
        try
        {
            using var menuBar = VbeMenus.FindMenuBar(_editor);
            return menuBar?.GetInt32("Height") ?? 0;
        }

        catch (Exception ex)
        {
            Log.Info($"surface: the menu bar's height could not be read ({ex.GetType().Name})");
            return 0;
        }
    }

    /// <summary>
    /// Whether the surface may cover everything native inside the frame.
    ///
    /// Only a page that has not loaded yet says no: covering the menu bar with a surface that
    /// cannot draw its own menus takes every menu away, so the native bar stays until the
    /// replacement is genuinely standing. Native tool windows stopped saying no long ago -
    /// today every one is replaced, ghosted, floated, or policed away, and the canvas is
    /// purely xlide.
    /// </summary>
    private bool CanCoverChrome() => _editorSurface is { IsReady: true };

    /// <summary>
    /// The synchronous resize path: bounds and nothing else. The full pass reads the object
    /// model and sweeps children for band regions, and per WM_SIZE tick of a drag that was
    /// the visible lag ("the resize draw lags behind the mouse", 2026-08-04). Inside the
    /// resize only the rectangle matters; the full pass follows at the settle.
    /// </summary>
    private void PlaceSurfaceFast()
    {
        if (_nativeVbeMode)
        {
            _nativeReturnBanner?.Follow(_frame, visible: _frame != 0 && Win32.IsWindowVisible(_frame));
            return;
        }

        if (
            _editorSurface is null
                || !_surfaceShown
                || _frame == 0
                || _documentArea == 0
                || !Win32.IsWindowVisible(_frame)
        )
        {
            return;
        }

        var startedAt = Environment.TickCount64;

        _editorSurface.Follow(SurfaceBounds(_frame, _documentArea, CanCoverChrome()), visible: true);

        // The full pass - window policing, band silencing, chrome - is object-model work,
        // and it was running once per frame event of a drag: measurable latency and repaint
        // churn (2026-08-05). The bounds followed above; everything else holds still until
        // the events pause, and then ONE full pass re-derives it all.
        _editorSurface.ArmPlacementSettle(PlacementSettleMilliseconds);

        PerfCounters.PlacementFast(Environment.TickCount64 - startedAt);
    }

    /// <summary>One quiet moment after the last frame event; then the full pass, once.</summary>
    private const uint PlacementSettleMilliseconds = 150;

    /// <summary>What the last followed pane event amounted to, geometry aside. An event that
    /// amounts to the same takes the fast path instead of the full cascade.</summary>
    private string? _lastFollowSubstance;

    /// <summary>
    /// A frame or document-area event: the frame moved, resized, was shown, or is going away.
    /// Bounds follow synchronously - that is what keeps the surface glued to the window - and
    /// the full pass waits for the settle, EXCEPT where eventfulness is the point: a hiding
    /// frame is the editor closing and the surface must go with it now, with no object-model
    /// work at all (lesson 27).
    /// </summary>
    private void OnFrameChanged()
    {
        if (_frame != 0 && !Win32.IsWindowVisible(_frame))
        {
            // Closing or minimizing the native editor abandons an unfinished unlock handoff.
            // The next show must bring XLIDE back even if no password prompt was ever opened.
            _nativeExplorerUnlockProject = null;
            _nativeUnlockPromptSeen = false;
            // The full pass takes its hide branch before any object-model call.
            RefreshSurfacePlacement();
            return;
        }

        PlaceSurfaceFast();
    }

    /// <summary>
    /// Recomputes where the surface belongs, now.
    ///
    /// For the moments that are not window events: a menu item has just opened or closed a native
    /// window, or the page has just come up. Waiting for the next window event leaves the wrong
    /// thing covered in the meantime.
    /// </summary>
    private void RefreshSurfacePlacement()
    {
        var placementStarted = Environment.TickCount64;
        using var activityScope = HostActivity.Enter("placement");

        if (_editorSurface is null || !_surfaceShown || _frame == 0 || _documentArea == 0)
        {
            Log.Verbose(
                $"placement: skipped (surface {(_editorSurface is null ? "none" : "up")}, "
                    + $"shown {_surfaceShown}, frame {_frame:X}, documents {_documentArea:X})"
            );
            return;
        }

        // The frame hiding is the editor's window closing: Alt+F4, its X, a shutdown's first
        // act. Placement work there is worse than pointless - reacting to the hide event with
        // the cutout pass put object-model calls INSIDE the editor's own close handling, and
        // the editor faulted under them, taking the host down (three crash records,
        // 2026-08-04: VBE7, ntdll, and this shim faulting by turn, each at a close; the
        // object-model pass of that day is the police pass of this one). A hidden
        // frame needs nothing covered; the surface hides with it, and the show event that
        // brings the frame back re-derives everything.
        // THE ONE PLACE THAT NOTICES THE EDITOR'S WINDOW COMING AND GOING, so it is where the
        // polling decision is re-taken. Only on the change: UpdatePolling restarts the timer, and
        // placement runs on every window event, every loader pulse and every pane follow - calling
        // it each time would reset a 1,000ms timer far more often than once a second and the tick
        // would never arrive at all.
        var frameVisible = Win32.IsWindowVisible(_frame);
        var frameBecameVisible = frameVisible && !_frameVisible;

        if (frameVisible != _frameVisible)
        {
            _frameVisible = frameVisible;
            UpdatePolling();
        }

        if (!frameVisible)
        {
            Log.Verbose("placement: the frame is not visible, hiding the surface with it");
            _editorSurface.Follow(default, visible: false);
            _nativeReturnBanner?.Hide();

            // The palette is owned, and owned windows do not follow a hidden owner. Left
            // alone it floats over the workbook after the editor closes and greets the next
            // Alt+F11 uninvited; it returns only when summoned.
            _browserPalette?.Hide();
            return;
        }

        if (_nativeVbeMode)
        {
            SetNativeChromeBands(visible: true);
            _editorSurface.Follow(default, visible: false);
            _nativeReturnBanner?.Follow(_frame, visible: true);
            return;
        }

        var covering = CanCoverChrome();

        // Before anything paints this cycle: on the synchronous WM_SIZE route this runs ahead
        // of the native layout, so a hidden band never gets to draw at all.
        SetNativeChromeBands(visible: !covering);

        var bounds = SurfaceBounds(_frame, _documentArea, covering);
        Log.Verbose($"placement: {bounds.Width}x{bounds.Height} at {bounds.Left},{bounds.Top}, covering {covering}");

        _editorSurface.Follow(bounds, visible: true);
        _editorSurface.SetChrome(menuBar: covering);

        // Keep ghosted Locals/Watches palettes off-screen after VBE7 shows or reactivates its
        // frame so DWM never paints "(Not Responding)" Ghost overlays over the editor (#580).
        KeepGhostPalettesOffScreen();

        // The canvas is purely xlide (developer, 2026-08-05), no exceptions: every native
        // window is a panel, a ghost, a palette of our own, or policed away. The cutout-hole
        // machinery that once let the Object Browser live here is dormant in the overlay,
        // retired with the native Browser itself.
        if (covering)
        {
            PoliceNativeToolWindows();

            if (frameBecameVisible)
            {
                // OverlayWindow reveals with SW_SHOWNOACTIVATE when VBE re-opens; reclaim keyboard
                // focus once the covering overlay is actually shown (#687).
                ScheduleReclaimStolenFocus();
            }
        }

        // Only a pass that did the full object-model work counts; the early exits are free.
        PerfCounters.PlacementFull(Environment.TickCount64 - placementStarted);
    }

    /// <summary>
    /// Silences or restores the windows the native menu bar and toolbars live in, by region
    /// rather than by visibility.
    ///
    /// Covering them was not enough: the bands paint without clipping their siblings, so
    /// every resize stamped the native menu bar straight over the surface - "the native menu
    /// bar bleeds thru", 2026-08-04. Hiding their windows was not enough either: the editor's
    /// own layout shows them again on every resize, and the beat between its show and our
    /// next hide is the same flash. An EMPTY window region ends the argument: the window
    /// stays exactly as visible as the editor believes, its layout never changes, and it owns
    /// no pixels to paint with - Office never sets or resets regions on these, so nothing
    /// fights back. The commands lose nothing: menu reading and execution go through the
    /// object model, which has driven invisible bars since the Standard toolbar was retired.
    ///
    /// Restored whenever the surface is not covering the chrome, which is the loading phase:
    /// a stalled loader retreats below the native menu bar, and the bar it retreats below
    /// must be a real one.
    /// </summary>
    private void SetNativeChromeBands(bool visible)
    {
        if (_frame == 0)
        {
            return;
        }

        var docks = CodePaneTracker.FindChildrenByClass(_frame, "MsoCommandBarDock");
        var changed = 0;

        foreach (var dock in docks)
        {
            // Region complexity: 0 is no region set, 1 is an empty one. Checked first because
            // setting a region forces a repaint, and this runs on every placement pass.
            var probe = Win32.CreateRectRgn(0, 0, 0, 0);
            var kind = Win32.GetWindowRgn(dock, probe);
            Win32.DeleteObject(probe);

            if (visible)
            {
                if (kind != 0)
                {
                    _ = Win32.SetWindowRgn(dock, 0, true);
                    changed++;
                }
            }

            else if (kind != 1)
            {
                var emptyRgn = Win32.CreateRectRgn(0, 0, 0, 0);

                if (emptyRgn != 0)
                {
                    if (Win32.SetWindowRgn(dock, emptyRgn, false) == 0)
                    {
                        Win32.DeleteObject(emptyRgn);
                    }

                    else
                    {
                        changed++;
                    }
                }
            }
        }

        if (changed > 0)
        {
            Log.Info(
                $"chrome bands: {(visible ? "restored" : "silenced")} {changed} of {docks.Count} native band window(s)"
            );
        }
    }

    /// <summary>
    /// Keeps the canvas purely xlide: no native tool window may stand docked and visible in
    /// the frame. This replaced the cutout-hole machinery (developer, 2026-08-05: "I'd like
    /// our canvas to be purely xlide") - holes meant tracking native windows pixel-for-pixel
    /// through a poll, and every window turned out to have a better home. The replaced
    /// windows (Project Explorer 6, Properties 7) are re-hidden if any native route re-shows
    /// them, and so is the Object Browser (2) now that its floating palette replaces it
    /// outright; the Locals and Watches ghosts (4, 3) are already exactly where they belong,
    /// visible to the object model and to nothing else. The Immediate window (5) stays
    /// hidden behind its mirror.
    /// </summary>
    private void PoliceNativeToolWindows()
    {
        var story = Log.VerboseEnabled ? new System.Text.StringBuilder() : null;

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);
                var type = window?.GetInt32("Type") ?? -1;

                if (window is null || type is not (2 or 3 or 4 or 6 or 7))
                {
                    continue;
                }

                if (type == 6 && _nativeExplorerUnlockProject is not null)
                {
                    continue;
                }

                var caption = window.GetString("Caption");

                if (!window.GetBool("Visible"))
                {
                    continue;
                }

                if (type is 3 or 4)
                {
                    // The ghosts are visible to the object model on purpose, and their
                    // palettes are not frame children. A DOCKED one is a ghost that failed
                    // to prepare or was re-docked by hand; hiding it keeps the canvas pure,
                    // at the price of that panel sitting idle until the next session.
                    if (caption is { Length: > 0 } && CodePaneTracker.FindChildByCaption(caption) != 0)
                    {
                        window.SetBool("Visible", false);
                        story?.Append($"; hid docked '{caption}'");
                    }

                    continue;
                }

                window.SetBool("Visible", false);
                story?.Append($"; hid '{caption}'");
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"police: the editor's windows could not be read ({ex.GetType().Name})");
        }

        if (story is { Length: > 0 })
        {
            Log.Verbose($"police{story}");
        }
    }

    /// <summary>
    /// One window's client area expressed in another's client coordinates, which is the space a
    /// child of the second is positioned in.
    ///
    /// The window manager does the mapping. Working the origin out from window and client
    /// rectangles means assuming symmetric borders and that nothing but a caption and a menu sits
    /// above the client area, and each of those is wrong somewhere: maximised windows,
    /// right-to-left layouts, and per-monitor scaling break a different one. The arithmetic version
    /// of this put the surface a toolbar's height too high, which is how it came to cover the
    /// toolbar.
    /// </summary>
    private static unsafe PixelRect ClientAreaIn(nint window, nint target)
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

        // The call reports a failure and a legitimate zero shift identically, so the last error is
        // cleared first and consulted only when it returns zero.
        Marshal.SetLastSystemError(0);

        if (Win32.MapWindowPoints(window, target, corners, 2) == 0 && Marshal.GetLastSystemError() != 0)
        {
            return default;
        }

        // Normalised, because a right-to-left parent mirrors the mapping and swaps the corners.
        return new PixelRect(
            Math.Min(corners[0].X, corners[1].X),
            Math.Min(corners[0].Y, corners[1].Y),
            Math.Max(corners[0].X, corners[1].X),
            Math.Max(corners[0].Y, corners[1].Y)
        );
    }
}
