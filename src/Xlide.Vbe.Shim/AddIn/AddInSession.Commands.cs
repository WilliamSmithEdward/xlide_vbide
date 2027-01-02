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
    /// Keeps the editing surface over whichever pane is being edited.
    ///
    /// Created on first use rather than at start-up, because until a pane exists there is nothing to
    /// cover and no rectangle to use. When no pane is visible the surface is hidden rather than
    /// destroyed: rebuilding a browser costs far more than leaving one parked off screen.
    /// </summary>
    private void FollowActivePane(IReadOnlyList<CodePane> panes)
    {
        if (_nativeVbeMode)
        {
            _nativeReturnBanner?.Follow(_frame, visible: _frame != 0 && Win32.IsWindowVisible(_frame));
            return;
        }

        // Stand down while an Immediate evaluation or test run owns Application.Run in RunMode
        // (for example `Workbooks.Open` creating VbaWindows before VBA storage streams finish
        // binding, which raises VBE7's "Error accessing file" modal if probed mid-open).
        // Break-mode stops are handled by UpdateDebugState(), and EvaluateImmediateCoreBody /
        // TestRunService catch up the active pane as soon as Application.Run returns.
        if ((_immediateEvaluationBusy || _testsRunning) && !_inBreak)
        {
            PlaceSurfaceFast();
            return;
        }

        using var activityScope = HostActivity.Enter("followActivePane");

        try
        {
            var pane = panes.FirstOrDefault(p => p.IsVisible && !IsEphemeralComponent(p.Component));

            Log.Verbose($"follow: {panes.Count} pane(s), covering '{pane.Component ?? "(none)"}'");

            if (pane.Window == 0)
            {
                // A visible pane that was filtered out is the evaluator's scratch module mid
                // evaluation. Everything stays as it is; the pane is gone a moment later.
                if (panes.Any(p => p.IsVisible))
                {
                    Log.Verbose("follow: only the evaluator's scratch pane is visible, staying put");
                    return;
                }

                OnNoVisiblePane();
                return;
            }

            // The surface is a peer of the document area, not of the documents inside it.
            //
            // Put among the panes, it was a sibling of them, and the editor raises a pane whenever
            // it activates one. That happens before anything can react, so switching module showed
            // the pane being activated, scrollbars and all, until the surface was raised again. It
            // is a race that cannot be won from the outside: the editor is always first.
            //
            // A child of the frame is not in that fight at all. Activating a pane reorders the
            // document area's children and leaves the frame's children alone, so nothing ever comes
            // between the surface and the panes it covers. It is positioned on the document area's
            // rectangle, so it still covers exactly that and nothing else.
            var documentArea = Win32.GetParent(pane.Window);
            var host = Win32.GetAncestor(pane.Window, Win32.GaRoot);

            if (documentArea == 0 || host == 0)
            {
                return;
            }

            // Remembered so that placement can be recomputed at moments that are not window
            // events: a menu item opening a native window, or the page announcing it is ready.
            _frame = host;
            _documentArea = documentArea;

            if (!EnsureSurfaceForFrame(host))
            {
                return;
            }

            // The surface covers the whole document area, not the rectangle of one pane. Switching
            // module is then a message to a surface that never moved and was never uncovered.
            //
            // The native panes keep running underneath, unchanged and never seen. They remain the
            // text of record, the compile target, and what the debugger drives.
            _surfaceShown = true;
            _watchingEmpty = false;
            UpdatePolling();

            // A drag is the same answer per mouse move with only rectangles changed, and the
            // frame routes already follow rectangles synchronously. Everything below - the
            // full placement with policing and bands, the module and project publishes, debug
            // state, resync - is for events that changed WHAT is on screen, not where its
            // edges sit this instant; running it per move tick was the drag latency of
            // 2026-08-05. A geometry-only event takes the fast path and arms the settle,
            // whose full pass re-derives placement once the events pause. Debug freshness
            // rides the poll bursts the step commands arm, as it already does.
            var substance = string.Join(
                "|",
                panes
                    .Where(p => !IsEphemeralComponent(p.Component))
                    .Select(p => p.Component + (p.IsVisible ? string.Empty : "~"))
            )
                + "\0"
                + pane.Window
                + "\0"
                + pane.Component
                + "\0"
                + (pane.Project ?? string.Empty);

            if (substance == _lastFollowSubstance)
            {
                PlaceSurfaceFast();
                return;
            }

            _lastFollowSubstance = substance;

            // One placement path for every trigger, so policing, chrome, and bounds cannot
            // drift apart between the window-event route and the recomputed one.
            RefreshSurfacePlacement();

            // The compare carries the workbook when the tracker could name one: two workbooks'
            // Module1 are two documents, and a name-only compare would never switch between
            // them. A tracker that cannot say (its project goes null when two open panes share
            // a caption) keeps the name-only behaviour.
            var followedDisplay = DisplayFromProjectId(pane.Project);

            var switchedModule = false;

            if (
                pane.Component is not null
                    && (pane.Component != _editorSurface.Module
                        || (followedDisplay is not null
                            && _editorSurface.Project is not null
                            && !string.Equals(
                                followedDisplay,
                                _editorSurface.Project,
                                StringComparison.OrdinalIgnoreCase
                            )))
            )
            {
                // Before the active document changes: activating a pane is the moment the host
                // may read the module - F5 is one keystroke away - so the text is made true.
                _editorSurface.FlushEdits();
                _activeDesignerTab = null;
                _activeHistoryTab = null;
                _activePqTab = null;

                // The object model's active pane resolves the owner a caption could not.
                _lastHostCaretSentTickMs = Environment.TickCount64;
                ShowModuleInSurface(pane.Component, pane.Project ?? ActivePaneOwner(pane.Component));
                switchedModule = true;
                _hostCaretFollow.OnHostActivatedDifferentModule(Environment.TickCount64);
                UpdatePolling();
            }

            PublishModules();
            PublishProjects();

            // The editor moves and activates panes as it steps, so this is also a signal that
            // execution may have moved on, and that the module may have been changed by something
            // other than the developer. Follow the host caret when the host switched modules (for
            // example Access Build Event opening a Form module for the first time, #686).
            UpdateDebugState();
            ResyncFromModule(followHostCaret: switchedModule || _hostCaretFollow.IsFollowing(Environment.TickCount64));
        }

        catch (Exception ex)
        {
            Log.Error("editor surface: could not follow the active pane", ex);
        }
    }

    /// <summary>
    /// Handles a key the editor owns, pressed while the surface has focus.
    ///
    /// The surface covers the pane the editor would have received these through, so without this
    /// they stop working: F5 no longer runs anything, and the browser underneath treats it as a
    /// request to reload the page, which throws away the document the developer is editing.
    ///
    /// A recognised key is always claimed, whether or not the command it names could run. Passing
    /// an unavailable F5 on to the document would reload it, which is a worse answer than nothing
    /// happening.
    /// </summary>
    private bool OnSurfaceKey(uint virtualKey)
    {
        // AltGr arrives as Ctrl+Alt with KeyDown; never hijack AltGr or Ctrl+Alt chords as Ctrl-only commands.
        var alt = (Win32.GetKeyState(0x12 /* VK_MENU */) & Win32.KeyDownMask) != 0;

        if (alt)
        {
            return false;
        }

        var shift = (Win32.GetKeyState(Win32.VkShift) & Win32.KeyDownMask) != 0;
        var control = (Win32.GetKeyState(Win32.VkControl) & Win32.KeyDownMask) != 0;

        // While the Keyboard Shortcuts modal is actively recording a keystroke, let every key
        // pass through to the page's recorder instead of firing VBE commands. Keep Ctrl+W /
        // Ctrl+F4 claimed (without closing a tab) so Chromium never closes the WebView2 host.
        if (_hotkeyRecording)
        {
            if (control && !shift && (virtualKey == VirtualKey.W || virtualKey == VirtualKey.F4))
            {
                return true;
            }

            return false;
        }

        // If the user explicitly assigned this exact chord to any custom keybinding (including
        // chords like Shift+F9, Ctrl+F2, Ctrl+Shift+S, or Ctrl+PageDown that default host rules
        // would otherwise claim), forward it directly to the editor page (#588).
        var pressedChord = KeybindingChord.Format(virtualKey, shift, control, alt: false);

        if (KeybindingChord.IsChordClaimed(pressedChord, _settings.EditorKeybindings))
        {
            Log.Verbose($"key: {pressedChord} claimed by user custom keybinding; forwarding to page");
            return false;
        }

        // Keys the surface owns are claimed here, before the host is asked about them. F1 opens the
        // host's help, and a key that reaches the host is gone: the browser's hook is the only place
        // it can be taken, and taking it means the command has to be asked for rather than left to
        // the document's own key handling.
        if (VbeCommands.SurfaceCommandForKey(virtualKey, shift, control) is { } surfaceCommand)
        {
            if (IsSurfaceCommandRemapped(surfaceCommand, _settings.EditorKeybindings))
            {
                Log.Verbose($"key: 0x{virtualKey:X2} -> {surfaceCommand} remapped by user; forwarding to page");
                return false;
            }

            Log.Info($"key: 0x{virtualKey:X2} -> surface {surfaceCommand}");
            _editorSurface?.RunEditorCommand(surfaceCommand);
            return true;
        }

        // The closing keys are handled above, as SURFACE commands, because the page is what has
        // tabs. They are still claimed here whatever happens to them, because unclaimed the
        // browser treats Ctrl+W as an instruction to close ITS window, which takes the whole
        // surface with it.
        //
        // They used to be answered here instead, by closing whatever module the host believed was
        // shown. With two workbooks open that belief drifts: the host held a null module and a
        // project belonging to the OTHER workbook while the page had TwinCaller active, so the key
        // was claimed and nothing closed at all (the developer, 2026-08-07).

        var command = VbeCommands.ForKey(virtualKey, shift, control);

        if (command == 0)
        {
            Log.Verbose(
                $"key: 0x{virtualKey:X2}{(shift ? " shift" : string.Empty)}{(control ? " ctrl" : string.Empty)} -> not ours"
            );
            return false;
        }

        if (IsHostCommandRemapped(command, _settings.EditorKeybindings))
        {
            Log.Verbose($"key: 0x{virtualKey:X2} -> host command {command} remapped by user; forwarding to page");
            return false;
        }

        Log.Info(
            $"key: 0x{virtualKey:X2}{(shift ? " shift" : string.Empty)}{(control ? " ctrl" : string.Empty)}"
                + $" -> {command.ToString(System.Globalization.CultureInfo.InvariantCulture)}"
        );

        // Claim the accelerator synchronously so WebView2 suppresses browser defaults (such as F5
        // reload), then run the host command on the next message-loop turn outside WebView2's
        // AcceleratorKeyPressed COM callback so modal dialogs or nested pumps cannot deadlock
        // WebView2 (#580).
        var capturedCommand = command;
        _editorSurface?.RunOnHostThread(
            () =>
            {
                var outcome = ExecuteEditorCommand(capturedCommand);

                // Compile's key says what its button says. The other claimed keys keep the native
                // editor's manners, where a key that does not apply is simply not answered.
                if (
                    !outcome.Ran
                    && capturedCommand == VbeCommands.Command.Compile
                    && RefusalWords("compile", capturedCommand, outcome.Detail) is { } words
                )
                {
                    _editorSurface?.Notify(words);
                }
            }
        );

        return true;
    }

    internal static bool IsSurfaceCommandRemapped(
        string surfaceCommand,
        IReadOnlyDictionary<string, string>? keybindings
    )
    {
        var (hotkeyId, defaultKeys) = surfaceCommand switch
        {
            "editor.action.quickCommand" => ("editor.action.quickCommand", "F1"),
            "xlide.panel.immediate" => ("xlide.pane.immediate", "Ctrl+G"),
            "xlide.panel.explorer" => ("xlide.pane.explorer", "Ctrl+R"),
            "xlide.panel.properties" => ("xlide.pane.properties", "F4"),
            "xlide.search.open" => ("xlide.search.open", "Ctrl+F"),
            "xlide.search.replace" => ("xlide.search.replace", "Ctrl+H"),
            "xlide.search.project" => ("xlide.search.project", "Ctrl+Shift+F"),
            "undo" => ("undo", "Ctrl+Z"),
            "redo" => ("redo", "Ctrl+Y"),
            _ => (null, null)
        };

        return hotkeyId is not null
            && defaultKeys is not null
            && IsKeybindingRemapped(hotkeyId, defaultKeys, keybindings);
    }

    internal static bool IsHostCommandRemapped(int command, IReadOnlyDictionary<string, string>? keybindings)
    {
        var (hotkeyId, defaultKeys) = command switch
        {
            VbeCommands.Command.ObjectBrowser => ("objectBrowser", "F2"),
            VbeCommands.Command.Run => ("run", "F5"),
            VbeCommands.Command.Break => ("break", "Ctrl+F5"),
            VbeCommands.Command.Reset => ("reset", "Shift+F5"),
            VbeCommands.Command.StepInto => ("stepInto", "F8"),
            VbeCommands.Command.StepOver => ("stepOver", "Shift+F8"),
            VbeCommands.Command.StepOut => ("stepOut", "Ctrl+Shift+F8"),
            VbeCommands.Command.RunToCursor => ("runToCursor", "Ctrl+F8"),
            VbeCommands.Command.ToggleBreakpoint => ("toggleBreakpoint", "F9"),
            VbeCommands.Command.SetNextStatement => ("setNextStatement", "Ctrl+F9"),
            VbeCommands.Command.ClearAllBreakpoints => ("clearAllBreakpoints", "Ctrl+Shift+F9"),
            VbeCommands.Command.Save => ("save", "Ctrl+S"),
            VbeCommands.Command.CallStack => ("callStack", "Ctrl+L"),
            VbeCommands.Command.Compile => ("compile", "Ctrl+Shift+C"),
            _ => (null, null)
        };

        return hotkeyId is not null
            && defaultKeys is not null
            && IsKeybindingRemapped(hotkeyId, defaultKeys, keybindings);
    }

    private static bool IsKeybindingRemapped(
        string hotkeyId,
        string defaultKeys,
        IReadOnlyDictionary<string, string>? keybindings
    )
    {
        if (keybindings is null || keybindings.Count == 0)
        {
            return false;
        }

        var canonicalDefault = KeybindingChord.Normalize(defaultKeys);

        if (
            keybindings.TryGetValue(hotkeyId, out var custom)
            && !string.Equals(KeybindingChord.Normalize(custom), canonicalDefault, StringComparison.OrdinalIgnoreCase)
        )
        {
            return true;
        }

        foreach (var pair in keybindings)
        {
            if (
                !string.Equals(pair.Key, hotkeyId, StringComparison.Ordinal)
                && string.Equals(
                    KeybindingChord.Normalize(pair.Value),
                    canonicalDefault,
                    StringComparison.OrdinalIgnoreCase
                )
            )
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Decides what no visible pane means, because it means two different things.
    ///
    /// During a switch there is a moment with no pane window at all: the editor keeps a window
    /// only for the active pane, and the old one is gone before the new one exists. The open list
    /// still counts both, so nothing is done and the next event resolves it. When the open list
    /// itself is empty, the developer closed every tab, and the surface stays exactly where it is
    /// showing its empty workspace: hiding it would hand the whole frame back to the native
    /// editor, and a developer with no tabs open still owns an editor.
    /// </summary>
    private void OnNoVisiblePane()
    {
        // The next pane to appear is a change of substance whatever its identity says.
        _lastFollowSubstance = null;

        if (_editorSurface is null || _frame == 0 || _documentArea == 0)
        {
            // No surface yet and no pane to hang one on: the empty-workspace path can still
            // stand one up over the bare frame.
            TryShowEmptyWorkspace();

            if (_editorSurface is null)
            {
                _surfaceShown = false;
            }

            return;
        }

        var open = ReadOpenModules();

        if (open is not { Count: 0 })
        {
            // A window gap mid-churn, or a pane list that is refusing: either way, not an empty
            // editor. Everything stays as it is.
            return;
        }

        Log.Info("editor surface: no panes open, showing the empty workspace");

        _surfaceShown = true;
        _watchingEmpty = true;
        _editorSurface.Clear();
        _editorSurface.ShowModules([], [], null, null);
        RefreshSurfacePlacement();
        UpdatePolling();
    }

    /// <summary>
    /// Runs one of the editor's commands, whichever way the developer asked for it.
    ///
    /// Every route goes through here: the key, the toolbar button, and the glyph margin. Having
    /// two of these is exactly how the toolbar's toggle came to set a breakpoint that was never
    /// drawn: the bookkeeping was on the key path and the button went straight at the command.
    /// </summary>
    private VbeCommands.CommandRun ExecuteEditorCommand(
        int command,
        bool skipDesignerApply = false,
        bool forceEditorCaret = false
    )
    {
        if (command == 0)
        {
            return VbeCommands.CommandRun.No("no such command");
        }

        using var activityScope = HostActivity.Enter("command", CommandPhaseName(command));

        // Any explicit user command after cancelling an interactive Save As clears the pending
        // Confirm-Close Save As hook so a later independent Ctrl+S never auto-closes the tab (#670).
        CancelPendingSaveAsCloseIfUnsaved();

        // The Object Browser is ours (developer, 2026-08-05): a floating themed window of our
        // own over the typelib catalog, outside the canvas. The native window - which cannot
        // float, cannot be adopted, and paints only docked (lesson 32) - is never opened at all.
        if (command == VbeCommands.Command.ObjectBrowser)
        {
            OpenBrowserPalette();
            return VbeCommands.CommandRun.Ok("the palette was opened");
        }

        // Reset and Design Mode end the paused session first; deferred break-mode edits flush
        // immediately once VBA returns to Design Mode (never pre-flush or prompt before Reset, #607).
        var endsBreakSession = command is VbeCommands.Command.Reset or VbeCommands.Command.DesignMode;
        var modeBeforeCommand = EffectiveProjectMode();

        if (_inBreak && modeBeforeCommand == DesignMode)
        {
            // VBA already left Break Mode before the 150ms poll ran (for example right after an
            // external or rapid Reset); clear break state and flush pending edits cleanly now.
            UpdateDebugState();
        }

        var inBreakNow = _inBreak || modeBeforeCommand == BreakMode;

        var isExecutionStep = command is VbeCommands.Command.Run
            or VbeCommands.Command.StepInto
            or VbeCommands.Command.StepOver
            or VbeCommands.Command.StepOut
            or VbeCommands.Command.RunToCursor
            or VbeCommands.Command.SetNextStatement;

        var needsGhostQuiesce = inBreakNow
            && (endsBreakSession
                || isExecutionStep
                || command is VbeCommands.Command.Break or VbeCommands.Command.Compile or VbeCommands.Command.Save);

        if (needsGhostQuiesce)
        {
            // Cancel and pause background cross-thread UIA walks of VBE7's Locals/Watches ghost
            // palettes BEFORE writing Break-Mode CodeModule diffs or executing Reset/Step/Continue.
            // Overlapping VBE7's Reset stack-frame teardown or single-step dispatch with an active
            // cross-thread UIA walk can hang or crash Excel (#638) or latch single-step (#607).
            _ghostReaders?.PauseAndCancel();

            if (endsBreakSession)
            {
                _deferredDebugCommands.Clear();
                _returnAfterDeferredRestore = null;

                if (command == VbeCommands.Command.Reset)
                {
                    _resetPendingUntilMs = Environment.TickCount64 + 1500;
                    _ghostReaders?.ClearLocalsReadings();
                }
            }
        }

        var formatBeforeSaveRestore = _formatBeforeSaveBreakRestore;
        _formatBeforeSaveBreakRestore = null;

        if (!endsBreakSession)
        {
            if (
                inBreakNow && _editorSurface?.HasPendingEdits == true
                && command is VbeCommands.Command.Run
                    or VbeCommands.Command.StepInto
                    or VbeCommands.Command.StepOver
                    or VbeCommands.Command.StepOut
                    or VbeCommands.Command.RunToCursor
                    or VbeCommands.Command.SetNextStatement
                    or VbeCommands.Command.Compile
                    or VbeCommands.Command.Save
            )
            {
                if (
                    !TryCommitDeferredBreakEdits(
                        out var blockingModule,
                        out var blockingProject,
                        out var blockingReason
                    )
                )
                {
                    // If automatic Format-on-Save during Break Mode rewrote existing Dim/header lines
                    // that VBE7 refuses without Reset, skip the automatic reformat instead of blocking
                    // Ctrl+S with a Reset prompt; the user's own safe edits were already committed (#607).
                    if (
                        command == VbeCommands.Command.Save
                        && skipDesignerApply
                        && formatBeforeSaveRestore is { } restore
                        && string.Equals(blockingModule, restore.Module, StringComparison.OrdinalIgnoreCase)
                        && (restore.Project is null
                            || blockingProject is null
                            || string.Equals(blockingProject, restore.Project, StringComparison.OrdinalIgnoreCase))
                        && _editorSurface.PendingDocuments().Count == 1
                    )
                    {
                        Log.Info(
                            $"save: skipping Break Mode Format-on-Save for '{restore.Module}' ({blockingReason}) so Ctrl+S stays in Break Mode"
                        );
                        _editorSurface.Sync(restore.Module, restore.Project, restore.Baseline, clearUnwritten: true);
                        _runtimeResetRequired.Remove(WrittenKey(restore.Module, restore.Project));
                        RefreshBreakDebugStatus();
                    }

                    else
                    {
                        const string pending =
                            "Code changes have not reached VBA. Reset to apply them before running, stepping, compiling or saving.";
                        var followUp = command switch
                        {
                            VbeCommands.Command.Save => "save",
                            VbeCommands.Command.Compile => "compile",
                            _ => null
                        };
                        _ghostReaders?.Resume();
                        _editorSurface.ConfirmBreakEdit(
                            blockingModule ?? _editorSurface.Module ?? "module",
                            blockingProject,
                            blockingReason,
                            followUp
                        );
                        return VbeCommands.CommandRun.No(pending);
                    }
                }
            }

            else if (!inBreakNow)
            {
                // The editor runs what the module holds, and acts on its own caret. Both are brought up to
                // date here, at the one moment it matters: running code the developer has not finished
                // typing is worse than a short pause before it starts. A toolbar button also takes focus
                // off the surface, which is when the two carets are furthest apart.
                _editorSurface?.FlushEdits();
            }
        }

        else if (!inBreakNow)
        {
            _editorSurface?.FlushEdits();
        }

        if (
            command is VbeCommands.Command.Run
                or VbeCommands.Command.StepInto
                or VbeCommands.Command.StepOver
                or VbeCommands.Command.StepOut
                or VbeCommands.Command.RunToCursor
                && (_pendingBreakpointRestores.Count > 0
                    || _pendingUserBreakpointToggles.Count > 0
                    || _deferredBreakpointRestores.Count > 0
                    || _selectionToPutBack is not null
                        || _breakpointTogglePostedThisTick
                        || (!_executingDeferredDebugCommand && _deferredDebugCommands.Count > 0))
        )
        {
            // FlushEdits(), an earlier write, or a deferred background module still has
            // breakpoint restores to arm before SyncCaretToPane() and execution.
            _deferredDebugCommands.Enqueue((command, skipDesignerApply));
            UpdatePolling();
            return VbeCommands.CommandRun.Ok("waiting for pending breakpoint restore");
        }

        if (command == VbeCommands.Command.Reset)
        {
            _deferredDebugCommands.Clear();
            _returnAfterDeferredRestore = null;
        }

        // Capture the observed pane BEFORE SyncCaretToPane runs so SetNextStatement and caller-frame
        // stepping baseline against the pre-command selection (#573).
        var preStepObservedPane = isExecutionStep ? (_breakStop.LastObservedPane ?? _breakStop.TrueStop) : null;

        var isWatchDialogCommand = command is VbeCommands.Command.QuickWatch or VbeCommands.Command.AddWatch;

        if (
            inBreakNow && isWatchDialogCommand && _editorSurface?.Module is { } watchModule
            && _editorSurface.HasUnwritten(watchModule, _editorSurface.Project)
        )
        {
            TryCommitDeferredBreakEditsForModule(watchModule, _editorSurface.Project);
        }

        var needsCaret = command is VbeCommands.Command.RunToCursor
            or VbeCommands.Command.SetNextStatement
            || (command is VbeCommands.Command.Run
                or VbeCommands.Command.StepInto
                or VbeCommands.Command.StepOver
                && !_inBreak);

        if (needsCaret)
        {
            SyncCaretToPane();
        }

        // Run with a designer tab holding the active slot runs THE FORM - the editor's own F5
        // with a designer window selected. The flush above still matters: the form's
        // code-behind may hold unwritten page edits, and running stale code is the same bug
        // running a stale module was.
        //
        // AND THE DOCUMENT IS FLUSHED THE SAME WAY, through the tab's own apply. The designer's
        // document is the transaction log and the form only catches up on an apply, so a run
        // that skipped it launched the last one: undo a control move, press F5, and the form on
        // screen still holds the move while the canvas beside it does not (the owner,
        // 2026-08-16, with a screenshot of a Hold button in two places). The run rides the
        // apply's callback, so a refused apply launches nothing and says why at the document.
        // The FILE is not written on the way: Run never saves in the native editor, and the
        // save that once rode here is the 2026-08-27 story at the "runOnly" callback.
        if (command == VbeCommands.Command.Run && _activeDesignerTab is { } designTab)
        {
            // A second launch aimed while the project is ALREADY running writes a design over a
            // live instance: the apply lands mid-run, the new form never stands, and every
            // designer open after it answers "has no designer" until the project resets (the
            // owner, 2026-08-19: "trying to launch a form, when a form is already active").
            // What the developer wants is the form that is standing, so it comes forward
            // instead. BREAK mode falls through past this fork on purpose: F5 stopped at a
            // breakpoint is CONTINUE, which is exactly the plain command below.
            var mode = EffectiveProjectMode();
            var standing = DialogWatch.RunningFormHandle(null);

            if (mode == RunMode || standing != 0 || _designerRunStanding is not null)
            {
                if (standing != 0)
                {
                    Win32.SetForegroundWindow(standing);
                    Log.Info("run form: a form is already standing; brought forward instead of launched again");
                    return VbeCommands.CommandRun.Ok(
                        "a form is already running - its window was brought forward; close it before launching again"
                    );
                }

                return VbeCommands.CommandRun.No(
                    "the project is already running - close the running form, or Reset, before launching another"
                );
            }

            if (mode == DesignMode)
            {
                if (!skipDesignerApply)
                {
                    _editorSurface?.RequestDesignerApplySave(
                        designTab.Module,
                        DisplayFromProjectId(designTab.ProjectId),
                        run: true
                    );
                    return VbeCommands.CommandRun.Ok("the designer tab applies, then runs");
                }

                return RunFormFromDesigner(designTab.Module, designTab.ProjectId);
            }
        }

        // Save with a designer tab holding the active slot is the designer's FlushEdits:
        // the tab's document lives in the PAGE, so the page applies it to the form and
        // calls back for the raw save ("saveOnly"). Ctrl+S is a HOST accelerator - the
        // page never sees the key at all, which is why a page-side binding alone read as
        // "CTRL+S still not working" from both halves (the owner, 2026-08-15).
        if (
            command == VbeCommands.Command.Save
                && !skipDesignerApply
                && _pqModalOpen
                && _editorSurface?.RequestPowerQueryApplySave(
                _activePqTab?.QueryName ?? string.Empty,
                _activePqTab is { } modalPq ? DisplayFromProjectId(modalPq.ProjectId) : null
            )
            == true
        )
        {
            Log.Info("save: requesting Power Query modal apply before workbook save");
            return VbeCommands.CommandRun.Ok("the Power Query modal applies its draft, then saves");
        }

        if (
            command == VbeCommands.Command.Save
                && !skipDesignerApply
                && _activeDesignerTab is { } saveTab
                && _editorSurface?.RequestDesignerApplySave(saveTab.Module, DisplayFromProjectId(saveTab.ProjectId))
            == true
        )
        {
            return VbeCommands.CommandRun.Ok("the designer tab applies, then saves");
        }

        if (
            command == VbeCommands.Command.Save
                && !skipDesignerApply
                && _pqHasDirtyDrafts
                && _editorSurface?.RequestPowerQueryApplySave(
                _activePqTab?.QueryName ?? string.Empty,
                _activePqTab is { } savePqTab ? DisplayFromProjectId(savePqTab.ProjectId) : null
            )
            == true
        )
        {
            Log.Info(
                $"save: requesting Power Query draft apply before workbook save (active='{_activePqTab?.QueryName ?? string.Empty}', tabs={_pqTabs.Count}, dirty={_pqHasDirtyDrafts})"
            );
            return VbeCommands.CommandRun.Ok("the Power Query tab applies, then saves");
        }

        if (
            command == VbeCommands.Command.Save && !skipDesignerApply && _settings.CodeStyle?.Enabled != false
                && _settings.CodeStyle?.AutoStyle?.FormatOnSave
                == true
                && _activeDesignerTab is null
                && _activeHistoryTab is null
                && _activePqTab is null
                && !_pqModalOpen
                && _editorSurface?.Module is { Length: > 0 } formatModule
        )
        {
            var formatDisplay = DisplayFromProjectId(_shownProject);

            if (inBreakNow && _editorSurface.TextOf(formatModule, formatDisplay) is { } preFormatText)
            {
                _formatBeforeSaveBreakRestore = (formatModule, formatDisplay, preFormatText);
            }

            if (_editorSurface.RequestFormatBeforeSave(formatModule, formatDisplay))
            {
                Log.Info($"save: requesting Code Style format-on-save for '{formatModule}' before workbook save");
                return VbeCommands.CommandRun.Ok("formatting active module before save");
            }

            _formatBeforeSaveBreakRestore = null;
        }

        // When saving across multiple open workbooks, ensure VBE's ActiveVBProject matches the
        // active tab's workbook (Power Query, Designer, or Code) so VBE's File -> Save persists
        // the right workbook instead of another open project such as PERSONAL.XLSB (#658).
        var saveProjectId = _shownProject;

        if (command == VbeCommands.Command.Save)
        {
            if (_activePqTab is { } activePq)
            {
                saveProjectId = activePq.ProjectId;
                var pqDisp = DisplayFromProjectId(activePq.ProjectId);

                if (!string.IsNullOrWhiteSpace(pqDisp))
                {
                    ActivateProject(pqDisp);
                }
            }

            else if (_activeDesignerTab is { } activeDesign)
            {
                saveProjectId = activeDesign.ProjectId;
                var designDisp = DisplayFromProjectId(activeDesign.ProjectId);

                if (!string.IsNullOrWhiteSpace(designDisp))
                {
                    ActivateProject(designDisp);
                }
            }

            else if (_activeHistoryTab is { } activeHistory)
            {
                saveProjectId = activeHistory.ProjectId;
                var historyDisp = DisplayFromProjectId(activeHistory.ProjectId);

                if (!string.IsNullOrWhiteSpace(historyDisp))
                {
                    ActivateProject(historyDisp);
                }
            }

            else if (
                saveProjectId is { Length: > 0 }
                && DisplayFromProjectId(saveProjectId) is { Length: > 0 } shownDisp
                && !IsActiveVbeProject(saveProjectId)
            )
            {
                ActivateProject(shownDisp);
            }
        }

        // A SAVE WRITES THE ANNOTATIONS FIRST. An annotation the developer typed is what they
        // meant the module to be, and the save is the moment the module is committed, so every
        // module of the workbook being saved whose annotations are not yet its attributes is
        // re-imported with them before the save goes (the owner, 2026-09-05: "apply it on save").
        // Under the setting, and only for modules with drift - a save with nothing to apply
        // touches nothing.
        if (command == VbeCommands.Command.Save && _settings.ApplyAttributesOnSave)
        {
            ApplyAnnotationsBeforeSave(saveProjectId);
        }

        // Toggling a breakpoint is bookkeeping as well as a command. The editor cannot report which
        // lines carry one, so the record kept here is the only thing the surface can draw from, and
        // a route that skips it sets a breakpoint that is real and invisible.
        if (command == VbeCommands.Command.ToggleBreakpoint)
        {
            ToggleBreakpoint(_editorSurface?.CaretLine ?? 0);
            return VbeCommands.CommandRun.Ok("the breakpoint was toggled");
        }

        /*
         * RUN RUNS THE PROCEDURE THE CURSOR IS IN, and it used to say "executed" when the cursor
         * was not in one.
         *
         * Measured with a witness only running can write - a module-level String the procedure
         * assigns - because "ran: true" is the claim under test and cannot also be the evidence:
         *
         *   caret inside the Sub          ran=true executed   witness "" -> "YES"
         *   caret on a declaration        ran=true executed   witness "" -> ""
         *   caret on Option Explicit      ran=true executed   witness "" -> ""
         *
         * Same answer, opposite outcomes, and no dialog to hint otherwise. That is the same false
         * success as the toolbar press that reported Reset while the command was greyed, and as
         * the Design Mode button that reported a toggle Excel was holding down.
         *
         * DESIGN MODE ONLY. In break, Run is CONTINUE - it resumes the stopped procedure and has
         * nothing to do with where the caret is sitting.
         */
        if (command == VbeCommands.Command.Run && ProjectModeNow() == DesignMode && ProcedureAtCaret() is null)
        {
            Log.Info("run: the caret is not inside a procedure, so there is nothing to run");
            _editorSurface?.Notify(
                "Run runs the procedure the cursor is in. "
                    + "Put the cursor inside one, or pick a test or a form to run."
            );
            return VbeCommands.CommandRun.No(
                "the cursor is not inside a procedure, so Run has nothing to run - "
                    + "put it inside the Sub or Function you mean"
            );
        }

        // PRESSING DESIGN MODE THROWS THE DEVELOPER'S RUN AWAY. Read before, said after.
        var stoppedBeforeThis = command == VbeCommands.Command.DesignMode && ProjectModeNow() == BreakMode;

        // And the toggle as it stands, so the poll can tell a press that MOVED it from one that
        // did nothing. Excel holds design mode down while a workbook's macros are disabled, and
        // the button reports success either way.
        if (command == VbeCommands.Command.DesignMode)
        {
            _designModeBefore = VbeCommands.HostIsInDesignMode(_editor);
        }

        if (
            (isExecutionStep || endsBreakSession)
            && (CallStackReader.IsProbing || _ghostReaders?.IsReadInFlight() == true
                || (!_executingDeferredDebugCommand && !endsBreakSession && _deferredDebugCommands.Count > 0))
        )
        {
            _ghostReaders?.PauseAndCancel();

            if (
                CallStackReader.IsProbing || _ghostReaders?.IsReadInFlight() == true
                || (!_executingDeferredDebugCommand && !endsBreakSession && _deferredDebugCommands.Count > 0)
            )
            {
                _deferredDebugCommands.Enqueue((command, skipDesignerApply));
                UpdatePolling();
                return VbeCommands.CommandRun.Ok(
                    CallStackReader.IsProbing
                        ? "deferred while Call Stack probe finishes"
                        : "deferred while Locals/Watches read finishes"
                );
            }
        }

        if (inBreakNow && isExecutionStep)
        {
            ReleaseGhostPaletteThreadFocus();
        }

        if (
            command is VbeCommands.Command.Run
                or VbeCommands.Command.StepInto
                or VbeCommands.Command.StepOver
                or VbeCommands.Command.StepOut
                or VbeCommands.Command.RunToCursor
        )
        {
            _resetPendingUntilMs = 0;
            PrepareNativeImmediateBeforeExecution();
            NoteExecutionLaunch();
        }

        if (inBreakNow && endsBreakSession)
        {
            _resetPendingUntilMs = Environment.TickCount64 + 1500;
            _ghostReaders?.PauseAndCancel();
            _ghostReaders?.ClearLocalsReadings();
        }

        var standingDialogsBeforeWatch = isWatchDialogCommand
            ? Diagnostics.DialogWatch
                .Dialogs()
                .Select(row => row.Window)
                .ToHashSet(StringComparer.Ordinal)
            : null;
        var watchPaneRestore = isWatchDialogCommand
            ? PreparePaneForWatchCommand(command, inBreakNow, forceEditorCaret)
            : null;

        var outcome = VbeCommands.Execute(_editor, command);
        var ran = outcome.Ran;

        if (!ran && watchPaneRestore is not null)
        {
            watchPaneRestore.Dispose();
            watchPaneRestore = null;
        }

        if (ran && isExecutionStep)
        {
            _lastLocalsKey = null;
            _ghostReaders?.InvalidateTail();

            if (inBreakNow && command != VbeCommands.Command.SetNextStatement)
            {
                _editorSurface?.ShowCurrentLine(null);
            }

            _breakStop.NoteExecutionStep(
                Environment.TickCount64,
                isSetNextStatement: command == VbeCommands.Command.SetNextStatement,
                preStepObservedPane: preStepObservedPane,
                isRunToCursor: command == VbeCommands.Command.RunToCursor
            );
        }

        if (ran && (isExecutionStep || command is VbeCommands.Command.Reset or VbeCommands.Command.Break))
        {
            ScheduleReclaimStolenFocus();
        }

        if (ran && command == VbeCommands.Command.ShowNextStatement && _inBreak)
        {
            RevealTrueBreakStop();
        }

        // A COMPILE ERROR IS FOLLOWED TO ITS LINE. The editor answers Compile with a modal and,
        // once that closes, its own caret on the token it complained about - in whichever module
        // holds it. The surface used to follow the module and not the caret, so the developer saw
        // the right module open at wherever its caret last was and had to find the error by hand
        // (#86). The command is POSTED, like Run: it has returned here before the compile has
        // run, so the box and the caret both come later, and a watch off this thread waits for
        // them.
        if (command == VbeCommands.Command.Compile && ran)
        {
            WatchCompileOutcome();
        }

        /*
         * EXCEL'S DESIGN MODE IS A STATE, AND IT USED TO BE AN INVISIBLE ONE.
         *
         * The toggle is the host's, not the editor's: while it is on, nothing runs at all, and
         * Reset, Break and Step Out are greyed on every bar that carries them - measured 0 of 6
         * Reset controls enabled, with the project reading design mode, no dialog standing, no
         * form showing and Excel's own surface still interactive. Pressing it while stopped also
         * discards the break: `published break, live 1, marker 6` becomes `published design,
         * live 2, marker none` on the next tick, silently.
         *
         * That is a developer's run gone and every debug command refusing, with a title bar
         * reading exactly as it would if the run had simply finished, and the way out is the same
         * button that greyed everything else. This says so, both ways.
         */
        //
        // ANSWERED FROM THE NEXT POLL, not from here. The toggle's own state does not change
        // under `Execute` - Office refreshes command bar state on its own schedule - so reading
        // it on the line after the press returns what it was BEFORE, and the first version of
        // this said "the host is now out of design mode" at the moment it went in. Caught in the
        // log by pressing it while stopped. The poll owns the host thread on an ordinary frame
        // and reads it a tick later, by which time it is true.
        if (command == VbeCommands.Command.DesignMode && ran)
        {
            _designModePressedWhileStopped = stoppedBeforeThis;
            _designModePresses = 3;

            // A press we ALREADY know does nothing is not reported as having done something. The
            // first one cannot know - the toggle is read back a tick later - but the second
            // onwards can, and a button that answers "executed" while nothing moves is the
            // false success this door has been cleaning out all week.
            if (_designModeStuck)
            {
                outcome = VbeCommands.CommandRun.No(
                    $"{Engine.HostApp.DisplayName} will not leave design mode, which usually means this file's macros "
                        + "are disabled; close it and reopen it with macros enabled"
                );
                ran = false;
            }
        }

        // AND A COMMAND GREYED BY IT SAYS WHICH STATE GREYED IT. A refusal that names only the
        // control is a dead end; this one names the way out. Asked only when a command was
        // actually turned away as greyed, so the extra read costs nothing on the usual path.
        if (
            !ran
            && outcome.Detail.StartsWith("currently disabled", StringComparison.Ordinal)
            && command != VbeCommands.Command.DesignMode
            && VbeCommands.HostIsInDesignMode(_editor)
        )
        {
            // TWO DESIGN MODES, AND THE ADVICE IS DIFFERENT. One the developer pressed, which the
            // toggle undoes; one the host is holding down because the file's macros are disabled,
            // which it will not. Telling the second to press Design Mode is advice that cannot
            // work - measured: the toggle stays -1 and Reset stays 0 of 6 however many times it
            // is pressed, while the button answers "executed" every time.
            Log.Info(
                $"command: {command} is greyed because {Engine.HostApp.DisplayName} is in design mode"
                    + (_designModeStuck ? ", which it will not leave" : string.Empty)
            );
            outcome = VbeCommands.CommandRun.No(
                $"{outcome.Detail} - {Engine.HostApp.DisplayName} is in DESIGN MODE, so "
                    + (_designModeStuck
                        ? "nothing will run, and it will not leave it - which usually means this "
                            + "file's macros are disabled; close it and reopen with macros enabled"
                        : "nothing will run; press Design Mode to leave it")
            );
            _editorSurface?.Notify(
                _designModeStuck
                    ? $"{Engine.HostApp.DisplayName} is in design mode and will not leave it, so that command is greyed. That "
                        + "usually means this file's macros are disabled - close it and reopen it "
                        + "with macros enabled."
                    : $"{Engine.HostApp.DisplayName} is in design mode, so that command is greyed. Press Design Mode to leave it."
            );
        }

        // A RESET THE EDITOR GREYS WHILE SOMETHING IS STOPPED HAS ONE MORE THING TO TRY.
        //
        // Issue #9: a break in which every debug command answered "currently disabled", nothing
        // the product offered could leave it, and the only remedy was restarting Excel - which
        // costs the developer every unsaved workbook in the host, not just their debugging
        // session. Run, Break, Reset, Design Mode, Step Out and Compile are all aimed at the
        // ACTIVE project, and this surface covers the editor's own windows, so the editor can be
        // left attending to a project that is not the stopped one.
        //
        // What a person does then is click the stopped project in the Project Explorer. So does
        // this: it brings a code pane of the stopped project forward and asks again, once. If the
        // refusal was real the second answer is the same one and nothing has been lost.
        if (!ran && command == VbeCommands.Command.Reset && AttendToStoppedProject() is { } woken)
        {
            outcome = VbeCommands.Execute(_editor, command);
            ran = outcome.Ran;
            Log.Info(
                $"reset: refused, so {woken} was brought forward and it was asked again - "
                    + (ran ? "it ran" : $"still refused ({outcome.Detail})")
            );
            outcome = ran
                ? VbeCommands.CommandRun.Ok($"executed after bringing {woken} forward")
                : VbeCommands.CommandRun.No($"{outcome.Detail}; {woken} is stopped and was brought forward first");
        }

        // A refused Call Stack looked broken rather than declined ("won't appear again",
        // 2026-08-05: the break had ended and the native command was disabled). The button
        // greys with the debug mode now, but a race between click and mode change still
        // deserves words instead of silence.
        if (!ran && command == VbeCommands.Command.CallStack)
        {
            _editorSurface?.Notify("Call Stack shows the stopped procedure chain; it needs break mode.");
        }

        // The Watch panel's own buttons are the only route to these now (the Debug menu's
        // items are retired), so a declined one has to say why rather than do nothing. The
        // editor disables Edit Watch until a watch is selected in the window the ghost
        // palette IS, and Quick Watch until an expression sits under the caret.
        if (!ran && command == VbeCommands.Command.EditWatch)
        {
            _editorSurface?.Notify("Edit Watch works on a selected watch; add one first.");
        }

        if (!ran && command == VbeCommands.Command.QuickWatch)
        {
            _editorSurface?.Notify("Quick Watch reads the expression at the cursor; put the caret on one first.");
        }

        // Clearing all breakpoints clears the editor's; the drawn record must follow, whichever
        // route asked for it - but only when VBE actually ran the command.
        if (ran && command == VbeCommands.Command.ClearAllBreakpoints)
        {
            ForgetBreakpoints();
        }

        // THE REFERENCES DIALOG CHANGES WHAT COMPILES, so the findings have to move with it.
        //
        // It is modal and returns here only once it has closed, so this is the moment after the
        // developer pressed OK. Ticking Word turns `Dim wd As Word.Application` from an error
        // into correct code and unticking it does the reverse - and that fact is in no module's
        // text, so a pass provoked by anything else would compare the same sources and leave the
        // project alone. Adding the reference is the fix the error itself recommends, and it has
        // to take effect when it is made rather than the next time something is typed.
        if (command == VbeCommands.Command.References)
        {
            InvalidateTypeLibraries();
            _analysis?.Reanalyse();
        }

        if (!ran && endsBreakSession)
        {
            _resetPendingUntilMs = 0;

            if (_inBreak)
            {
                _ghostReaders?.Resume();
            }
        }

        else if (ran && command == VbeCommands.Command.Reset)
        {
            if (EffectiveProjectMode() != BreakMode)
            {
                _resetPendingUntilMs = 0;
                UpdateDebugState();
            }

            else
            {
                // VBE7 posted Reset onto its message queue; arm the 16ms fast poll so
                // UpdateDebugState flushes deferred Break-Mode edits on the next pump turn
                // without waking GhostReaderThread while Reset tears down the stack frame (#638).
                _resyncPanePolls = Math.Max(_resyncPanePolls, 2);
                UpdatePolling();
            }
        }

        // VBE7's Add Watch, Edit Watch, and Quick Watch commands post WM_COMMAND and return
        // before the #32770 modal opens (~50ms later), whereas References runs synchronously.
        // Watch off-thread for the modal to open and close before restoring the Break-Mode
        // selection, invalidating tail caches, refreshing GhostReaderThread in both Design Mode
        // and Break Mode, and reclaiming keyboard focus from off-screen ghost palettes (#636, #639).
        if (isWatchDialogCommand)
        {
            if (ran && standingDialogsBeforeWatch is not null)
            {
                WatchModalWatchDialogOutcome(standingDialogsBeforeWatch, watchPaneRestore);
            }

            else
            {
                watchPaneRestore?.Dispose();
            }
        }

        else if (command == VbeCommands.Command.References)
        {
            ScheduleReclaimStolenFocus();
        }

        // A save just cleaned the workbook - but the flag flips a beat AFTER the command
        // returns because VBE posts Save asynchronously. Open the post-save settle window so
        // an immediate pre-save `Saved = false` read never poisons the 500 ms cache, and arm
        // fast resync polls so the dot clears on the first tick after Excel finishes saving (#658).
        if (ran && command == VbeCommands.Command.Save)
        {
            NoteWorkbookSaveRequested();
            PublishModules();
            _resyncPanePolls = Math.Max(_resyncPanePolls, 5);

            // SAVING EXPORTS. The folder a project keeps under source control always equals the
            // last saved workbook, so somebody on the folder with another editor sees an ordinary
            // working tree. Only when the project has a repository; a project under none is left
            // exactly as it was.
            ExportForSourceControl(saveProjectId);
        }

        // Defer the immediate debug-state read after posting Run/Step/SetNextStatement/Reset so we
        // neither synchronously probe VBE7's modal Call Stack dialog on the OLD stop (#560) nor
        // wake GhostReaderThread while a posted Reset is still in VBE7's message queue (#638).
        WatchDebugState(
            immediate: !(ran && (isExecutionStep || endsBreakSession)),
            clearClassExpansions: isExecutionStep || endsBreakSession
        );

        // A command can change the native window landscape - the Object Browser above all -
        // and no event the tracker recognises announces it. The menu route always re-derived
        // placement after executing; this route learned the same manners (2026-08-05, the
        // Browser opening invisible under the surface).
        RefreshSurfacePlacement();

        return outcome;
    }

    /// <summary>
    /// Resets the paused VBA session after the developer confirms the Break-Mode edit dialog,
    /// flushes all deferred Break-Mode edits into <c>CodeModule</c>, and completes any requested
    /// non-execution follow-up action (<c>save</c>, <c>compile</c>, <c>native</c>, or <c>closeSave</c>) (#607).
    /// </summary>
    private void ApplyBreakEditResetAndFollowUp(string? followUp, string? closeModule, string? closeProject)
    {
        if (_inBreak || EffectiveProjectMode() != DesignMode)
        {
            var resetOutcome = ExecuteEditorCommand(VbeCommands.Command.Reset);

            if (!resetOutcome.Ran && EffectiveProjectMode() != DesignMode)
            {
                if (RefusalWords("reset", VbeCommands.Command.Reset, resetOutcome.Detail) is { } words)
                {
                    _editorSurface?.Notify(words);
                }

                return;
            }
        }

        if (EffectiveProjectMode() == DesignMode)
        {
            CompleteBreakEditFollowUp(followUp, closeModule, closeProject);
            return;
        }

        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        _ = Task.Run(async () =>
        {
            var deadline = Environment.TickCount64 + 3000;

            while (!_stopped && Environment.TickCount64 < deadline)
            {
                await Task
                    .Delay(25)
                    .ConfigureAwait(false);

                var settled = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);

                if (!surface.RunOnHostThread(() =>
                    {
                        try
                        {
                            if (EffectiveProjectMode() == DesignMode)
                            {
                                CompleteBreakEditFollowUp(followUp, closeModule, closeProject);
                                settled.TrySetResult(true);
                            }

                            else
                            {
                                settled.TrySetResult(false);
                            }
                        }

                        catch (Exception ex)
                        {
                            Log.Error("break reset: follow-up failed", ex);
                            settled.TrySetResult(true);
                        }
                    }))
                {
                    return;
                }

                if (await settled.Task.ConfigureAwait(false))
                {
                    return;
                }
            }
        });
    }

    private void CompleteBreakEditFollowUp(string? followUp, string? closeModule, string? closeProject)
    {
        if (_inBreak)
        {
            UpdateDebugState();
        }

        _editorSurface?.FlushEdits(includeDeferredBreak: true);

        switch (followUp)
        {
            case "save":
                RunCommand("save", null);
                break;

            case "compile":
                RunCommand("compile", null);
                break;

            case "native":
                EnterNativeVbeMode();
                break;

            case "closeSave":
                if (!string.IsNullOrWhiteSpace(closeModule))
                {
                    OnModuleCloseRequested(closeModule, closeProject, "save");
                    PublishModules();
                }

                break;
        }
    }

    /// <summary>
    /// Opens the Break-Mode edit confirmation dialog on demand when the developer clicks the
    /// status-bar <c>Paused (Reset needed)</c> indicator (#607).
    /// </summary>
    private void ReviewPendingBreakEdit()
    {
        if (_editorSurface is not { } surface || (!_inBreak && EffectiveProjectMode() != BreakMode))
        {
            return;
        }

        var (pendingEdits, blockingModule, blockingProject, blockingReason) = ComputeBreakPendingStatus();

        if (!string.Equals(pendingEdits, "reset", StringComparison.Ordinal))
        {
            RefreshBreakDebugStatus();
            return;
        }

        surface.ConfirmBreakEdit(
            blockingModule ?? surface.Module ?? "module",
            blockingProject ?? surface.Project,
            blockingReason,
            followUp: null
        );
    }

    private static string CommandPhaseName(int command) => command switch
    {
        VbeCommands.Command.Run => "run",
        VbeCommands.Command.Break => "break",
        VbeCommands.Command.Reset => "reset",
        VbeCommands.Command.StepInto => "stepInto",
        VbeCommands.Command.StepOver => "stepOver",
        VbeCommands.Command.StepOut => "stepOut",
        VbeCommands.Command.RunToCursor => "runToCursor",
        VbeCommands.Command.SetNextStatement => "setNextStatement",
        VbeCommands.Command.ShowNextStatement => "showNextStatement",
        VbeCommands.Command.ToggleBreakpoint => "toggleBreakpoint",
        VbeCommands.Command.ClearAllBreakpoints => "clearAllBreakpoints",
        VbeCommands.Command.Compile => "compile",
        VbeCommands.Command.Save => "save",
        VbeCommands.Command.CallStack => "callStack",
        VbeCommands.Command.References => "references",
        VbeCommands.Command.ObjectBrowser => "objectBrowser",
        VbeCommands.Command.DesignMode => "designMode",
        _ => command.ToString(System.Globalization.CultureInfo.InvariantCulture)
    };

    /// <summary>Pre-format baseline held briefly across an automatic Break Mode Format-on-Save
    /// round-trip so Reset-requiring reformatting on existing declarations/headers is skipped
    /// cleanly instead of blocking Ctrl+S (#607).</summary>
    private (string Module, string? Project, string Baseline)? _formatBeforeSaveBreakRestore;

    /// <summary>The editor's own caret: the active code pane's module, project and selection.</summary>
    private sealed record PaneSelection(
        string Module,
        string? ProjectId,
        int StartLine,
        int StartColumn,
        int EndLine,
        int EndColumn
    );

    /// <summary>Where the editor's own caret is right now, or null when no code pane is active.</summary>
    private PaneSelection? ActivePaneSelection()
    {
        try
        {
            using var pane = _editor.GetObject("ActiveCodePane");

            if (pane is null)
            {
                return null;
            }

            Span<int> selection = stackalloc int[4];
            pane.InvokeInt32s("GetSelection", selection);

            using var module = pane.GetObject("CodeModule");
            using var component = module?.GetObject("Parent");
            var name = component?.GetString("Name");

            if (name is null || selection[0] < 1)
            {
                return null;
            }

            // Named with its workbook, for the same reason the debugger's stop is: two open
            // workbooks can each hold the module's name.
            string? projectId = null;

            try
            {
                using var collection = component?.GetObject("Collection");
                using var owner = collection?.GetObject("Parent");
                projectId = owner is null ? null : ProjectReader.Identity(owner).Id;
            }

            catch (Exception)
            {
                // The workbook stays unnamed, and the module resolves shown-project-first.
            }

            var (startCharColumn, endCharColumn) = FromVbeByteSelection(
                module,
                selection[0],
                selection[1],
                selection[2],
                selection[3]
            );
            return new PaneSelection(name, projectId, selection[0], startCharColumn, selection[2], endCharColumn);
        }

        catch (Exception ex)
        {
            Log.Info($"pane: the active code pane would not say where it is ({ex.GetType().Name})");
            return null;
        }
    }

    /// <summary>
    /// Waits off the host thread for a posted native Watch modal (<c>Add Watch</c>,
    /// <c>Edit Watch</c>, or <c>Quick Watch</c>) to appear and then close, after which the
    /// Break-Mode pane selection is restored, <see cref="GhostReaderThread"/> refreshes Watches
    /// (in both Design Mode and Break Mode), and focus returns to XLIDE's surface (#636).
    /// </summary>
    private void WatchModalWatchDialogOutcome(HashSet<string> standingBefore, WatchPaneRestoreScope? restoreScope)
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            restoreScope?.Dispose();
            return;
        }

        _ = Task.Run(
            async () =>
            {
                var appearDeadline = Environment.TickCount64 + 1500;
                string? watchDialogWindow = null;

                while (!_stopped && Environment.TickCount64 < appearDeadline)
                {
                    await Task
                        .Delay(35)
                        .ConfigureAwait(false);

                    try
                    {
                        foreach (var dialog in DialogWatch.Dialogs())
                        {
                            if (!standingBefore.Contains(dialog.Window))
                            {
                                watchDialogWindow = dialog.Window;
                                break;
                            }
                        }
                    }

                    catch
                    {
                        // Best-effort poll while dialog appears.
                    }

                    if (watchDialogWindow is not null)
                    {
                        break;
                    }
                }

                if (watchDialogWindow is not null)
                {
                    var closeDeadline = Environment.TickCount64 + 600_000;

                    while (!_stopped && Environment.TickCount64 < closeDeadline)
                    {
                        await Task
                            .Delay(45)
                            .ConfigureAwait(false);

                        var stillOpen = false;

                        try
                        {
                            foreach (var dialog in DialogWatch.Dialogs())
                            {
                                if (string.Equals(dialog.Window, watchDialogWindow, StringComparison.Ordinal))
                                {
                                    stillOpen = true;
                                    break;
                                }
                            }
                        }

                        catch
                        {
                            stillOpen = false;
                        }

                        if (!stillOpen)
                        {
                            break;
                        }
                    }
                }

                if (!surface.RunOnHostThread(() =>
                    {
                        restoreScope?.Dispose();

                        if (_stopped || _nativeVbeMode)
                        {
                            return;
                        }

                        _ghostReaders?.InvalidateTail();

                        if (!IsResetPending && (_inBreak || EffectiveProjectMode() == DesignMode))
                        {
                            _ghostReaders?.SetLocalsEnabled(_inBreak);
                            _ghostReaders?.Resume();
                            _ghostReaders?.RequestRead();
                        }

                        ScheduleReclaimStolenFocus();
                    }))
                {
                    restoreScope?.Dispose();
                }
            }
        );
    }

    /// <summary>
    /// Waits, off the host thread, for what a Compile just started comes to: nothing, or the
    /// editor's "Compile error" box. The box is modal on the host thread, so what it says can
    /// only be read from another thread and only while it stands; once it has gone - the
    /// developer pressed OK, or the api's own compile route answered it - the editor's caret is
    /// on the token it named, and the surface is taken there on the host thread.
    ///
    /// A compile that raises no box within fifteen seconds is taken to have passed. A box that
    /// has appeared is waited on for as long as it stands, within reason.
    /// </summary>
    private void WatchCompileOutcome()
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        _ = Task.Run(
            async () =>
            {
                string? error = null;
                var started = Environment.TickCount64;
                var deadline = started + 15000;

                while (Environment.TickCount64 < deadline)
                {
                    await Task
                        .Delay(50)
                        .ConfigureAwait(false);

                    // A box the api's compile route or the dialog guard answered between two reads
                    // here still counts: the watch keeps what it answered and when.
                    var (answered, answeredAt) = Diagnostics.DialogWatch.LastAnswered;

                    if (answeredAt > started && answered.Contains("Compile error", StringComparison.OrdinalIgnoreCase))
                    {
                        error = Regex
                            .Replace(answered, @"\s+", " ")
                            .Trim();
                        break;
                    }

                    var standing = false;

                    try
                    {
                        foreach (var dialog in Diagnostics.DialogWatch.Dialogs())
                        {
                            if (dialog.Text.Contains("Compile error", StringComparison.OrdinalIgnoreCase))
                            {
                                error = Regex
                                    .Replace(dialog.Text, @"\s+", " ")
                                    .Trim();
                                standing = true;

                                // Seen: from here the wait is for the developer, not for the editor.
                                deadline = Environment.TickCount64 + 600000;
                            }
                        }
                    }

                    catch (Exception)
                    {
                        // A window that vanished mid-read; the next pass reads again.
                    }

                    if (error is not null && !standing)
                    {
                        break;
                    }
                }

                if (error is null)
                {
                    return;
                }

                var said = error;
                surface.RunOnHostThread(() => FollowCompileError(said));
            }
        );
    }

    /// <summary>
    /// Takes the surface to where a compile error left the editor's caret: the module the error
    /// is in, with the token it named selected the way the native editor selects it - and says
    /// what the error box said, since the box has gone by the time the surface can move.
    /// </summary>
    private void FollowCompileError(string error)
    {
        var at = ActivePaneSelection();

        if (at is null || IsEphemeralComponent(at.Module))
        {
            Log.Info($"compile: {error} - the editor has no code pane to follow");
            return;
        }

        var leavingNonCodeTab = _activeDesignerTab is not null
            || _activeHistoryTab is not null
            || _activePqTab is not null;

        if (leavingNonCodeTab)
        {
            _activeDesignerTab = null;
            _activeHistoryTab = null;
            _activePqTab = null;
        }

        if (
            leavingNonCodeTab
            || !string.Equals(at.Module, _editorSurface?.Module, StringComparison.OrdinalIgnoreCase)
            || !string.Equals(at.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
        )
        {
            ShowModuleInSurface(at.Module, at.ProjectId);

            if (leavingNonCodeTab)
            {
                PublishModules();
            }
        }

        // Named with its module, so the page places it once that module is showing: the switch
        // above lands on the page's own time, and an unnamed caret went into the editor that was
        // still active (the first live run of this, 2026-10-08: the right module, caret at 1:1).
        _editorSurface?.Select(
            at.Module,
            DisplayFromProjectId(at.ProjectId),
            at.StartLine,
            at.StartColumn,
            at.EndLine,
            at.EndColumn
        );

        Log.Info($"compile: {error} - {at.Module}({at.StartLine},{at.StartColumn})");
        _editorSurface?.Notify($"{error} - {at.Module}, line {at.StartLine}.");
    }

    /// <summary>
    /// A designer window left standing for a form the Run command was aimed at. Measured
    /// 2026-08-14, one layer per trace: the command POSTS the editor's own action, so a
    /// synchronous put-down un-aims it and the run degrades to the Macros dialog; and a
    /// put-down on the tick that sees the mode LEAVE design lands between run-start and the
    /// form window appearing, and the launching form dies with its designer. Natively the
    /// designer stands visible behind the running form, so that is what this does: down on
    /// the tick that sees the run OVER (design again after not-design), or on the deadline
    /// when the run never took hold.
    /// </summary>
    private (string Module, string ProjectId, long Deadline, bool SawRun)? _designerRunStanding;

    /// <summary>
    /// Runs a form the way the editor's own Run does with its designer selected. The Run
    /// command aims at the editor's active window, so the form's native designer window is
    /// made visible and focused - this product otherwise keeps designer windows down - and
    /// goes back down through <see cref="_designerRunStanding"/> once the run has taken
    /// hold, because the command's action is posted and putting the window down here would
    /// un-aim it before the action reads its target.
    /// </summary>
    private VbeCommands.CommandRun RunFormFromDesigner(string moduleName, string projectId)
    {
        try
        {
            using var component = FindComponent(moduleName, projectId, out _);

            if (component is null)
            {
                return VbeCommands.CommandRun.No($"no component named {moduleName}");
            }

            using var window = component.CallObject("DesignerWindow");

            if (window is null)
            {
                return VbeCommands.CommandRun.No($"{moduleName}'s designer window would not open");
            }

            // ARMED BEFORE THE WINDOW IS SHOWN. Showing it raises a window event, the event runs
            // the designer checks, and those put every designer tab back down - so arming after
            // the command left a gap wide enough for the aimed window to be hidden inside it,
            // which is what happened (2026-08-17). The deadline starts here for the same reason:
            // it measures the run, and the run is about to start.
            NoteExecutionLaunch();
            _designerRunStanding = (moduleName, projectId, Environment.TickCount64 + 3000, false);
            FormDesignService.StandingForRun = moduleName;

            window.SetBool("Visible", true);
            window.Invoke("SetFocus");

            Log.Info($"run form: {moduleName} through the editor's own Run");
            var outcome = VbeCommands.Execute(_editor, VbeCommands.Command.Run);

            WatchDebugState(immediate: false);

            return outcome.Ran ? VbeCommands.CommandRun.Ok($"ran {moduleName}") : outcome;
        }

        catch (Exception ex)
        {
            // The exception is over if the run never started, and leaving it armed would keep a
            // designer window standing for the three seconds until the deadline collected it.
            _designerRunStanding = null;
            FormDesignService.StandingForRun = null;
            Log.Error($"run form: {moduleName} would not run", ex);
            return VbeCommands.CommandRun.No($"{moduleName}'s designer would not take focus");
        }
    }

    /// <summary>
    /// Writes what the developer typed back into the module.
    ///
    /// The module is the text of record. Everything else in the host reads it and nothing reads the
    /// surface: the compiler, the debugger, the file the workbook saves, and the analyzer all go to
    /// the module, so an edit that has not reached it has not happened. Before this existed, typing
    /// in the surface changed nothing at all: the code would not run, would not save, and the
    /// analyzer went on reporting defects in text the developer had already fixed.
    ///
    /// The whole module is replaced rather than the changed range applied. The host's own line
    /// operations are one call per line and its line numbers shift under each other as they are
    /// applied, so replacing once is faster and shifts nothing under anything.
    ///
    /// A REPLACE IS TWO CALLS, AND THE EDITOR CAN REFUSE THE SECOND. This used to claim its failure
    /// mode was a module unchanged. It is not, and the difference is a developer's code: the delete
    /// lands, the add is refused partway, and what is left is neither body. Measured 2026-08-09 - a
    /// module of 2,002 working lines was asked to take a body the editor would not have, and came
    /// back holding 31,956 lines of the new one. The route replied ok. So the old text is kept in
    /// hand and put back if the write is refused, on both paths, and the complaint is RETURNED
    /// rather than only logged.
    ///
    /// Null means it was written. Anything else is what went wrong, in words, for the caller to
    /// show and for the door to answer with.
    ///
    /// Some writes reset a stopped project, so break-mode writes are limited below to a single
    /// statement line after the current stop. Ordinary writes are debounced rather than sent per
    /// keystroke.
    /// </summary>
    /// <param name="keepEveryCharacter">
    /// Refuse the write, and put back what the module held, if the host converts a character on
    /// the way in rather than storing it.
    ///
    /// TRUE FOR IMPORT ONLY, and the asymmetry is the whole point. The host stores module text in
    /// the system ANSI code page, so a character outside it is converted by Excel before this
    /// product sees it. Where the developer's good copy lives decides what to do about that:
    ///
    ///   IMPORT: the good copy is the FILE, and it is safe on disk. Refusing costs nothing they
    ///   still have. Accepting costs them the file, because the module now differs from it, so the
    ///   next export is ticked "will write" and overwrites their source with the converted text.
    ///   Measured 2026-08-09: a repository file carrying Cyrillic came back byte for byte
    ///   destroyed after one import and one export, with "1 changed, 0 failed" reported at both.
    ///
    ///   TYPING: the good copy is on the SURFACE and nowhere else. Refusing leaves the page and
    ///   the module disagreeing for as long as the tab stays open, which is the state the tabs
    ///   setting was removed for. So typing is told once and not refused; it cannot destroy a file
    ///   either way, because the module never held the good version for an export to write.
    /// </param>
    private readonly record struct ModuleWriteOutcome(
        string? ProjectId,
        string? ProjectDisplay,
        int? Round,
        bool SyncedBuffer
    );
}
