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
    private long _resetPendingUntilMs;
    private long _lastStationaryGhostPollAtMs;
    private long _lastNativeImmediateTailInvalidateAtMs;
    private string? _lastGhostStopSignature;
    private string? _lastGhostFrameSignature;
    private string? _lastGhostProcedure;
    private int _ghostPublishScheduled;

    private bool IsResetPending => _resetPendingUntilMs > 0 && Environment.TickCount64 < _resetPendingUntilMs;

    private void NotifyGhostReadingUpdated()
    {
        if (_stopped || _nativeVbeMode || IsResetPending)
        {
            return;
        }

        var surface = _editorSurface;

        if (surface is not { IsReady: true })
        {
            return;
        }

        if (Interlocked.Exchange(ref _ghostPublishScheduled, 1) != 0)
        {
            return;
        }

        if (!surface.RunOnHostThread(() =>
            {
                Interlocked.Exchange(ref _ghostPublishScheduled, 0);

                if (_stopped || _nativeVbeMode || IsResetPending)
                {
                    return;
                }

                var modeNow = EffectiveProjectMode();

                if (_inBreak && modeNow == BreakMode)
                {
                    PublishLocals(stopped: true, requestRead: false);
                    PublishWatches(stopped: true, requestRead: false);
                }

                else if (!_inBreak && modeNow == DesignMode)
                {
                    PublishWatches(stopped: false, requestRead: false);
                }
            }))
        {
            Interlocked.Exchange(ref _ghostPublishScheduled, 0);
        }
    }

    /// <summary>
    /// Reads the mirrored Locals window and forwards what changed to the panel.
    ///
    /// Runs on every debug-state read: entering a break, every step (each is a command, and
    /// commands start the watch), and the polls in between. The reading is diffed as a whole,
    /// so sitting in a break costs a read and no message.
    /// </summary>
    private void PublishLocals(bool stopped, bool requestRead = true)
    {
        if (_editorSurface is null)
        {
            return;
        }

        if (!stopped)
        {
            if (_lastLocalsKey is not null)
            {
                _lastLocalsKey = null;
                _editorSurface.ShowLocals(stopped: false, null, []);
            }

            return;
        }

        // Asks for a fresh read and shows the latest one that has landed; the reading thread
        // answers within a tick or two. Until it does - or while reads are failing - an empty
        // snapshot stands in, so the panel honestly shows a stopped emptiness rather than
        // whatever it said before the break.
        if (requestRead && !IsResetPending)
        {
            _ghostReaders?.SetLocalsEnabled(true);
            _ghostReaders?.Resume();
            _ghostReaders?.RequestRead();
        }

        var snapshot = _ghostReaders?.Locals ?? new LocalsReader.LocalsSnapshot(null, []);

        if (IsStaleFrameLocalsSnapshot(snapshot))
        {
            if (!IsResetPending)
            {
                _ghostReaders?.SetLocalsEnabled(true);
                _ghostReaders?.Resume();
                _ghostReaders?.RequestRead();
            }

            return;
        }

        var context = EffectiveLocalsContext(snapshot);

        var rows = SurfaceLocals(snapshot, context);
        var key =
            $"{context}\u0001{string.Join('\u0001', rows.Select(r => $"{r.Depth}:{r.Expression}={r.Value}:{r.Kind}:{r.Expandable}:{r.Expanded}"))}";

        if (key == _lastLocalsKey)
        {
            return;
        }

        _lastLocalsKey = key;
        _editorSurface.ShowLocals(stopped: true, context, rows);
        Log.Info($"locals: {rows.Length} row(s) at {context ?? "(no context)"}");
    }

    /// <summary>The debug mode the page last heard, so an unchanged mode sends nothing.</summary>
    private string? _lastPublishedMode;
    private (
        string? Mode,
        string? PendingEdits,
        string? BlockingModule,
        string? BlockingReason
    ) _lastPublishedDebugStatus;

    private (
        string PendingEdits,
        string? BlockingModule,
        string? BlockingProject,
        string? BlockingReason
    ) ComputeBreakPendingStatus()
    {
        var surface = _editorSurface;

        if (surface is null || !surface.HasPendingEdits)
        {
            return ("none", null, null, null);
        }

        var pending = surface.PendingDocumentsWithBaselines();

        if (pending.Count == 0)
        {
            return ("none", null, null, null);
        }

        var hasSafeDiff = false;

        foreach (var (moduleName, projectDisplay, text, docBaseline) in pending)
        {
            var key = WrittenKey(moduleName, projectDisplay);

            if (_runtimeResetRequired.TryGetValue(key, out var declinedText))
            {
                if (string.Equals(declinedText, text, StringComparison.Ordinal))
                {
                    return ("reset", moduleName, projectDisplay, "activeCallSite");
                }

                _runtimeResetRequired.Remove(key);
            }

            var baseline = docBaseline;

            if (
                baseline is null
                    && !_breakNativeBaselines.TryGetValue(key, out baseline)
                    && !_writtenModules.TryGetValue(key, out baseline)
            )
            {
                try
                {
                    using var found = FindComponent(moduleName, ProjectIdFromDisplay(projectDisplay), out _);
                    baseline = found is null ? null : ProjectReader.ReadSource(found);

                    if (baseline is not null)
                    {
                        _breakNativeBaselines[key] = baseline;
                    }
                }

                catch
                {
                    baseline = null;
                }
            }

            if (
                Core.Editor.ModuleText.FirstLineTooLong(text) is not null
                    || Core.Editor.LineDiff.CountLines(text) > Core.Editor.ModuleText.MostLines
            )
            {
                return ("reset", moduleName, projectDisplay, "largeRewrite");
            }

            if (baseline is null)
            {
                hasSafeDiff = true;
                continue;
            }

            var plan = Core.Editor.BreakModeEditPlan.Plan(baseline, text);

            if (plan.Kind == Core.Editor.BreakModeEditKind.RequiresReset)
            {
                return ("reset", moduleName, projectDisplay, Core.Editor.BreakModeEditPlan.ReasonCode(plan.Reason));
            }

            if (plan.Kind == Core.Editor.BreakModeEditKind.Safe)
            {
                hasSafeDiff = true;
            }
        }

        return hasSafeDiff ? ("safe", null, null, null) : ("none", null, null, null);
    }

    /// <summary>
    /// Tells the page which debug mode the editor is in ("design", "run", or "break") alongside
    /// ambient deferred-edit status while paused (#607).
    /// </summary>
    private void PublishDebugMode(int mode)
    {
        var name = mode == BreakMode ? "break" : mode == DesignMode ? "design" : "run";
        string? pendingEdits = null;
        string? blockingModule = null;
        string? blockingReason = null;

        if (mode == BreakMode)
        {
            (pendingEdits, blockingModule, _, blockingReason) = ComputeBreakPendingStatus();
        }

        _lastPublishedMode = name;
        var status = (name, pendingEdits, blockingModule, blockingReason);

        if (status == _lastPublishedDebugStatus)
        {
            return;
        }

        _lastPublishedDebugStatus = status;
        _editorSurface?.ShowDebugMode(name, pendingEdits, blockingModule, blockingReason);
    }

    private void RefreshBreakDebugStatus()
    {
        if (_inBreak || _lastPublishedMode == "break")
        {
            PublishDebugMode(BreakMode);
        }
    }

    /// <summary>What the Watch panel was last sent, so an unchanged reading sends nothing.</summary>
    private string? _lastWatchesKey;

    /// <summary>
    /// Reads the mirrored Watches window and forwards what changed to the Watch panel, on the
    /// same cadence as the Locals mirror above.
    /// </summary>
    private void PublishWatches(bool stopped, bool requestRead = true)
    {
        if (_editorSurface is null)
        {
            return;
        }

        if (requestRead && !IsResetPending && (stopped || EffectiveProjectMode() == DesignMode))
        {
            _ghostReaders?.SetLocalsEnabled(stopped);
            _ghostReaders?.Resume();
            _ghostReaders?.RequestRead();
        }

        var reading = _ghostReaders?.Watches ?? [];
        var rows = SurfaceWatches(reading);
        var context = stopped ? EffectiveLocalsContext(_ghostReaders?.Locals, allowWhenSnapshotEmpty: true) : null;

        var key =
            $"{(stopped ? "1" : "0")}\u0001{context}\u0001{string.Join('\u0001', rows.Select(r => $"{r.Depth}:{r.Expression}={r.Value}:{r.Kind}@{r.Context}:{r.Expandable}:{r.Expanded}"))}";

        if (key == _lastWatchesKey)
        {
            return;
        }

        _lastWatchesKey = key;
        _editorSurface.ShowWatches(stopped, rows, context);
        Log.Info($"watch: {rows.Length} row(s) (stopped={stopped})");
    }

    private void ScheduleDesignModeWatchRefresh()
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        _ = Task.Run(async () =>
        {
            await Task
                .Delay(140)
                .ConfigureAwait(false);

            surface.RunOnHostThread(() =>
            {
                if (_stopped || _nativeVbeMode || _inBreak || IsResetPending || EffectiveProjectMode() != DesignMode)
                {
                    return;
                }

                _ghostReaders?.InvalidateTail();
                _ghostReaders?.SetLocalsEnabled(false);
                _ghostReaders?.Resume();
                _ghostReaders?.RequestRead();
            });
        });
    }

    private void UpdateDebugState()
    {
        if (_selectingCallStackFrame || CallStackReader.IsProbing)
        {
            return;
        }

        using var activityScope = HostActivity.Enter("updateDebugState");

        try
        {
            var mode = EffectiveProjectMode();

            // VBE7 briefly reports RunMode (~10-20ms) while closing its native Call Stack dialog
            // and activating a caller pane in another module (#573). Hold Break Mode state across
            // the transient blip so TrueStop and Call Stack frame 0 are not wiped mid-transition.
            if (
                mode == RunMode
                && _inBreak
                && !_breakStop.ShouldLeaveBreakOnRunMode(Environment.TickCount64, _nativeVbeMode)
            )
            {
                SyncCurrentLineForShownModule();
                Log.Verbose("debug: holding break state across transient RunMode read");
                return;
            }

            // Collapses to one line per state in the development log.
            Log.Verbose(
                $"debug: mode {mode} ({(mode == BreakMode ? "break" : mode == DesignMode ? "design" : "run")})"
            );

            PublishDebugMode(mode);

            // A designer window a Run was aimed at goes down when the run is OVER (both the
            // target project back in DesignMode AND no runtime UserForm visible on screen), or
            // at the deadline when the run never took hold. Checking the target project's own
            // mode plus visible ThunderDFrame windows keeps modeless forms and multi-workbook
            // launches alive past the 3-second startup deadline (#565).
            if (_designerRunStanding is { } standing)
            {
                var targetExecuting = ProjectModeOf(standing.ProjectId) != DesignMode;
                var runningFormVisible = DialogWatch.HasAnyRunningForm();
                var action = DesignerRunGuard.EvaluateDesignerRunStanding(
                    targetExecuting,
                    runningFormVisible,
                    standing.SawRun,
                    Environment.TickCount64,
                    standing.Deadline
                );

                if (action == DesignerRunGuard.StandingAction.Running)
                {
                    if (!standing.SawRun)
                    {
                        _designerRunStanding = (standing.Module, standing.ProjectId, standing.Deadline, true);
                    }
                }

                else if (action == DesignerRunGuard.StandingAction.PutBackDown)
                {
                    _designerRunStanding = null;
                    FormDesignService.StandingForRun = null;
                    _lastExecutionLaunchAt = 0;
                    FormDesignService.LastExecutionLaunchAt = 0;

                    try
                    {
                        using var ranForm = FindComponent(standing.Module, standing.ProjectId, out _);

                        if (ranForm is not null)
                        {
                            // The service directly, not the guarded put-down: this IS the end of
                            // the exception, and the guard fields were cleared above.
                            FormDesignService.KeepDesignerDown(ranForm, force: true);
                            Log.Info($"run form: {standing.Module}'s designer put back down");
                        }
                    }

                    catch
                    {
                        // A component gone mid-run has no window left to put down.
                    }

                    UpdatePolling();
                }
            }

            if ((_deferredDesignerMarkup.Count > 0 || _deferredPublishProperties) && !IsDesignerAccessBlocked())
            {
                FlushDeferredDesignerMarkup();
                FlushDeferredProperties();
                UpdatePolling();
            }

            // THE TITLE BAR SAYS THE MODE, because it is the one piece of state a developer needs
            // at a glance from another window: whether the thing they alt-tabbed away from is
            // sitting at a breakpoint. Design is said too, rather than left blank: a mode you only
            // see sometimes is one you cannot rely on reading, and a window saying nothing is
            // indistinguishable from one that has stopped reporting.
            // Remembered rather than applied from here. The mode is known at this moment and the
            // workbook is cheap to read while the project object is already in hand; the MODULE
            // changes at a different moment entirely, so the caption is composed by
            // RefreshWindowTitle, which the tab strip's own publish also calls.
            //
            // The workbook as the SHELL spells it, not as the project id does. The id is a
            // lowercased path, so composing from it put "debugfixture.xlsm" on the title bar of a
            // file called DebugFixture.xlsm.
            _titleMode = mode == BreakMode ? "break" : mode == DesignMode ? "design" : "running";
            RefreshWindowTitle();

            // The read answered, so the busy episode, if there was one, is over.
            _debugReadFailureLogged = false;

            // What the Design Mode press actually did, read once Office has refreshed the toggle.
            if (_designModePresses > 0 && --_designModePresses == 0)
            {
                var nowInDesignMode = VbeCommands.HostIsInDesignMode(_editor);

                /*
                 * A PRESS THAT MOVED NOTHING IS THE INTERESTING ONE.
                 *
                 * Excel holds design mode down for a workbook whose macros are DISABLED, and it
                 * will not let go of it: measured on a one-module workbook opened with macros
                 * off, the toggle stays -1 and every Reset control stays greyed however many
                 * times the button is pressed, while the button answers "executed" each time.
                 * Nothing the product offers clears that, which is the whole of issue #9's
                 * "only restarting Excel works" - and the way out is not this button at all, it
                 * is opening the workbook again with macros enabled.
                 */
                _designModeStuck = nowInDesignMode && _designModeBefore == nowInDesignMode;

                Log.Info(
                    $"design mode: the host is now {(nowInDesignMode ? "IN" : "out of")} it"
                        + (_designModeStuck ? " and would not leave when asked" : string.Empty)
                        + (nowInDesignMode && !_designModeStuck && _designModePressedWhileStopped
                            ? ", and the break it was in has gone with it"
                            : string.Empty)
                );

                _editorSurface?.Notify(
                    _designModeStuck
                        ? $"{Engine.HostApp.DisplayName} would not leave design mode. That usually means this file's "
                            + "macros are disabled - nothing will run and Reset stays greyed until it "
                            + "is closed and reopened with macros enabled."
                        : nowInDesignMode
                            ? (_designModePressedWhileStopped
                                ? $"{Engine.HostApp.DisplayName} is now in design mode, which ended the run you had stopped. "
                                    + "Nothing will run, and Reset stays greyed, until you press "
                                    + "Design Mode again."
                                : $"{Engine.HostApp.DisplayName} is now in design mode. Nothing will run, and Reset, Break "
                                    + "and Step Out stay greyed, until you press Design Mode again.")
                            : $"{Engine.HostApp.DisplayName} has left design mode. Code will run again."
                );
            }

            if (mode != BreakMode)
            {
                _resetPendingUntilMs = 0;
                _lastStationaryGhostPollAtMs = 0;
                _lastNativeImmediateTailInvalidateAtMs = 0;
                _lastGhostStopSignature = null;

                if (mode == RunMode)
                {
                    _ghostReaders?.PauseAndCancel();
                }

                if (_inBreak)
                {
                    _inBreak = false;
                    _breakStop.OnLeaveBreak();
                    _editorSurface?.ShowCurrentLine(null);
                    _lastStopFollowed = null;
                    _lastGhostStopSignature = null;
                    _lastGhostFrameSignature = null;
                    _lastGhostProcedure = null;
                    _markerJudgedFor = null;
                    _markerCarries = false;
                    _debugStopUnplaced = false;

                    // The project is running again, however it got there - a developer pressing
                    // Reset, the code finishing, anything. Whatever refused the last recovery is
                    // about a session that is over, so the next one may ask again.
                    _immediateResetAsked = false;
                    _immediateResetRefused = false;

                    // Locals are forgotten at exit so the NEXT break starts empty rather than
                    // showing the previous break's variables; configured Watches persist across
                    // Design Mode and refresh to their Design-Mode state once settled (#636).
                    _ghostReaders?.PauseAndCancel();
                    _ghostReaders?.ClearLocalsReadings();
                    ClearClassLocalExpansions();
                    ClearBreakHoverCache();

                    // Reset ended the stopped run. Any edits deferred while paused live only in
                    // the surface, so flush all of them now that VBA is back in Design Mode (#607).
                    ClearBreakEditCaches();

                    if (mode == DesignMode && _editorSurface?.HasPendingEdits == true)
                    {
                        _editorSurface.FlushEdits(includeDeferredBreak: true);
                    }

                    PublishLocals(stopped: false);
                    PublishWatches(stopped: false, requestRead: false);
                    ClearCallStackState(notifySurface: true);

                    if (mode == DesignMode)
                    {
                        ReclaimStolenFocusIfNeeded();
                        ScheduleDesignModeWatchRefresh();
                    }

                    Log.Info($"debug: mode {mode}, not stopped");
                }

                else
                {
                    if (mode == DesignMode && _editorSurface?.HasDeferredBreakEdits == true)
                    {
                        ClearBreakEditCaches();
                        _editorSurface.FlushEdits(includeDeferredBreak: true);
                    }

                    if (mode == DesignMode && _lastWatchesKey is null)
                    {
                        PublishWatches(stopped: false, requestRead: false);
                    }
                }

                return;
            }

            if (IsResetPending)
            {
                return;
            }

            PublishLocals(stopped: true, requestRead: false);
            PublishWatches(stopped: true, requestRead: false);

            using var pane = _editor.GetObject("ActiveCodePane");

            if (pane is null)
            {
                if (!_breakStop.PendingStep && _deferredDebugCommands.Count == 0)
                {
                    _ghostReaders?.SetLocalsEnabled(true);
                    _ghostReaders?.Resume();
                    _ghostReaders?.RequestRead();
                }

                return;
            }

            Span<int> selection = stackalloc int[4];
            pane.InvokeInt32s("GetSelection", selection);

            var line = selection[0];

            if (line < 1)
            {
                return;
            }

            using var module = pane.GetObject("CodeModule");
            using var component = module?.GetObject("Parent");
            var name = component?.GetString("Name");

            // Stopped inside the evaluator's scratch frame is not somewhere the developer can be
            // taken: the module is ours and about to vanish. The stop is real, so the marker
            // rules below still run against whatever module is showing; only the switch is
            // refused.
            if (name is not null && IsEphemeralComponent(name))
            {
                return;
            }

            // THE STOPPED MODULE IS NAMED WITH ITS WORKBOOK, and the marker is only drawn once
            // the surface is showing it.
            //
            // A bare name resolves shown-project-first, so with two workbooks each holding a
            // Shapes a stop in one of them switched the surface to the OTHER one's - and the
            // marker below went on regardless, at a line number belonging to a module that never
            // ran. That is the reading in issue #9's photograph: a current-statement marker on an
            // `Enum` member, a line no debugger can stop at, in a module the developer had not
            // launched. A marker on the wrong line is worse than none, because it is the one
            // thing on screen that says where execution is.
            string? stoppedIn = null;

            try
            {
                using var collection = component?.GetObject("Collection");
                using var owner = collection?.GetObject("Parent");
                stoppedIn = owner is null ? null : ProjectReader.Identity(owner).Id;
            }

            catch (Exception)
            {
                // The workbook simply stays unnamed, and the checks below take the safer branch.
            }

            var observedPane = name is null ? (BreakLocation?)null : new BreakLocation(stoppedIn, name, line);
            var paneMoved = observedPane is { } currentPane && !currentPane.Matches(_breakStop.LastObservedPane);
            string? observedProcedure = null;

            if (module is not null && observedPane is not null && (!_inBreak || _breakStop.PendingStep || paneMoved))
            {
                try
                {
                    observedProcedure = module
                        .CallToString("ProcOfLine", line, 0)
                        ?.Trim();
                }

                catch
                {
                    // ProcOfLine is best-effort; BreakStopTracker handles null cleanly.
                }
            }

            var observedLineCanCarryStatement = true;

            if (
                _breakStop.PendingStep
                && _breakStop.PendingStepIsSetNextStatement
                && observedPane is { } snsPane
                && string.Equals(snsPane.Module, _editorSurface?.Module, StringComparison.OrdinalIgnoreCase)
                && (snsPane.ProjectId is null
                    || string.Equals(snsPane.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase))
            )
            {
                observedLineCanCarryStatement = Core.Editor.Breakpoints.CanCarryCurrentLine(SurfaceLines(), line);
            }

            var poll = _breakStop.OnBreakPoll(
                observedPane,
                Environment.TickCount64,
                inNativeVbeMode: _nativeVbeMode,
                observedProcedure: observedProcedure,
                observedLineCanCarryStatement: observedLineCanCarryStatement
            );

            var stopSignature = $"{stoppedIn}\u0001{name}\u0001{line}\u0001{_breakStop.ViewingFrameIndex}";
            var stopMoved = !_inBreak
                || poll.StopChanged
                || poll.PaneNavigationChanged
                || !string.Equals(stopSignature, _lastGhostStopSignature, StringComparison.Ordinal);
            var frameOwnerSignature = $"{stoppedIn}\u0001{name}\u0001{_breakStop.ViewingFrameIndex}";
            var procChanged = !string.IsNullOrEmpty(observedProcedure)
                && !string.IsNullOrEmpty(_lastGhostProcedure)
                && !string.Equals(observedProcedure, _lastGhostProcedure, StringComparison.OrdinalIgnoreCase);
            var frameChanged = _lastGhostFrameSignature is not null
                && (!string.Equals(frameOwnerSignature, _lastGhostFrameSignature, StringComparison.Ordinal)
                    || procChanged);

            if (stopMoved)
            {
                _lastGhostStopSignature = stopSignature;
                _lastGhostFrameSignature = frameOwnerSignature;

                if (!string.IsNullOrEmpty(observedProcedure))
                {
                    _lastGhostProcedure = observedProcedure;
                }

                else if (frameChanged)
                {
                    _lastGhostProcedure = null;
                }

                _lastStationaryGhostPollAtMs = 0;

                if (frameChanged)
                {
                    _ghostReaders?.ClearLocalsReadings();
                }

                else
                {
                    _ghostReaders?.InvalidateTail();
                }
            }

            var nowTick = Environment.TickCount64;

            if (_nativeImmediateOpen && nowTick - _lastNativeImmediateTailInvalidateAtMs >= 2500)
            {
                _lastNativeImmediateTailInvalidateAtMs = nowTick;
                _lastStationaryGhostPollAtMs = 0;
                _ghostReaders?.InvalidateTail();
            }

            if (!_breakStop.PendingStep && _deferredDebugCommands.Count == 0 && !IsResetPending)
            {
                _ghostReaders?.SetLocalsEnabled(true);
                _ghostReaders?.Resume();

                if (stopMoved || _ghostReaders?.Locals is null || nowTick - _lastStationaryGhostPollAtMs >= 1000)
                {
                    _lastStationaryGhostPollAtMs = nowTick;
                    _ghostReaders?.RequestRead();
                }
            }

            // Switch surface to VBE7's ActiveCodePane when entering Break Mode, when a step lands,
            // or when VBE7 itself navigated to another pane (for example clicking Show on a caller
            // in the native VBE Call Stack dialog or running Show Next Statement) (#573).
            if (name is not null && (!_inBreak || poll.StopChanged || poll.PaneNavigationChanged))
            {
                var leavingNonCodeTab = _activeDesignerTab is not null
                    || _activeHistoryTab is not null
                    || _activePqTab is not null;

                if (leavingNonCodeTab)
                {
                    _activeDesignerTab = null;
                    _activeHistoryTab = null;
                    _activePqTab = null;
                }

                var switchedModule = !string.Equals(name, _editorSurface?.Module, StringComparison.OrdinalIgnoreCase)
                    || !string.Equals(stoppedIn, _shownProject, StringComparison.OrdinalIgnoreCase);

                if (switchedModule)
                {
                    ShowModuleInSurface(name, stoppedIn);
                }

                if (leavingNonCodeTab || switchedModule)
                {
                    PublishModules();
                }
            }

            var trueStop = _breakStop.TrueStop;
            var trueStopPlaced = trueStop is { } activeStop
                && activeStop.MatchesModule(_shownProject, _editorSurface?.Module);

            /*
             * AND A LINE THAT CANNOT CARRY A STATEMENT CANNOT BE THE CURRENT ONE.
             *
             * VBA compiles the whole project before it runs anything, so one module that does not
             * parse stops every procedure in every other module - and the editor answers by
             * stopping on the line the COMPILER complained about. For a declarations-section
             * error that is `Option Explicit`, an `Enum` member or a `Type` field: measured at
             * line 1 of a module whose only fault was a duplicate Enum member, with the active
             * project still reading design mode. Nothing is executing there and nothing ever
             * could, so a current-statement marker on it is the same false claim the breakpoint
             * margin used to make on those lines, and the rule that stopped that one answers this.
             *
             * Judged strictly against TrueStop (never against a caller frame or GoTo target) once
             * per stop, because whether a line sits inside a Type or an Enum needs the whole module.
             */
            if (trueStopPlaced && trueStop is { } stopToJudge && !stopToJudge.Matches(_markerJudgedFor))
            {
                _markerJudgedFor = stopToJudge;
                _markerCarries = Core.Editor.Breakpoints.CanCarryCurrentLine(SurfaceLines(), stopToJudge.Line);
            }

            var drawnLine = _breakStop.CurrentLineForShownModule(_shownProject, _editorSurface?.Module, _markerCarries);

            if (trueStop is { } loggedStop && trueStopPlaced && !_markerCarries)
            {
                if (!_debugStopUnplaced)
                {
                    _debugStopUnplaced = true;
                    Log.Info(
                        $"debug: stopped at line {loggedStop.Line} of {loggedStop.Module}, "
                            + "which is not an executable statement - the editor stops on the line "
                            + "a compile error names, and nothing is running there"
                            + " - no current-line marker was drawn"
                    );
                }
            }

            else if (trueStopPlaced)
            {
                _debugStopUnplaced = false;
            }

            if (
                drawnLine is { } nativeStopLine && trueStop is { } stopForMap && _editorSurface?.TryGetPendingDocText(
                    stopForMap.Module,
                    DisplayFromProjectId(stopForMap.ProjectId),
                    out var pendingStopText
                )
                == true
            )
            {
                drawnLine = MapDeferredBreakStopLine(
                    stopForMap.ProjectId,
                    stopForMap.Module,
                    nativeStopLine,
                    pendingStopText
                );
            }

            _editorSurface?.ShowCurrentLine(drawnLine);

            if (poll.StopChanged && trueStop is { } newTrueStop)
            {
                _lastStopFollowed = (newTrueStop.ProjectId, newTrueStop.Module, newTrueStop.Line);
                _lastCallStackStopKey = null;
                ClearBreakHoverCache();
            }

            // THE CARET FOLLOWS THE STOP (or an explicit native VBE jump such as Call Stack -> Show),
            // once per move. Never re-sent on steady polls, so mid-break clicks and scrolling in
            // Monaco are never fought (#88, #573).
            if (
                poll.ShouldFollowCaret
                && name is not null
                    && string.Equals(name, _editorSurface?.Module, StringComparison.OrdinalIgnoreCase)
                    && (stoppedIn is null
                        || string.Equals(stoppedIn, _shownProject, StringComparison.OrdinalIgnoreCase))
            )
            {
                var (charCol, _) = FromVbeByteSelection(module, line, selection[1], line, selection[1]);
                var column = Math.Max(1, charCol);
                var surfaceCaretLine = MapSurfaceLineIfDeferred(stoppedIn, null, name, line);
                _editorSurface?.Select(
                    name,
                    DisplayFromProjectId(stoppedIn),
                    surfaceCaretLine,
                    column,
                    surfaceCaretLine,
                    column,
                    preserveFocus: true
                );
            }

            if (
                poll.ShouldRepublishCallStack
                && trueStop is { } callStackStop
                && (!_markerJudgedFor.HasValue || _markerCarries)
                && !callStackStop.Matches(_lastCallStackStopKey)
            )
            {
                _lastCallStackStopKey = callStackStop;

                if (string.Equals(_settings.CallStackMode, "fullChain", StringComparison.OrdinalIgnoreCase))
                {
                    PublishFullCallStack(callStackStop.ProjectId, callStackStop.Module, callStackStop.Line);
                }

                else
                {
                    var stopModule = trueStopPlaced ? module : null;
                    PublishCurrentCallStackFrame(
                        callStackStop.ProjectId,
                        callStackStop.Module,
                        callStackStop.Line,
                        stopModule
                    );
                }
            }

            else if (poll.IsNonExecutionJump && name is not null)
            {
                SyncFullCallStackActiveFrameForNativeJump(stoppedIn, name, observedProcedure, line);
            }

            else if (poll.ReturnedToTrueStop && _callStackFrames.Count > 0)
            {
                RefreshCallStackDisplayLines(forcePublish: true, activeIndexOverride: 0);
            }

            else
            {
                RefreshCallStackDisplayLines();
            }

            if (!_inBreak)
            {
                Log.Info($"debug: stopped at {name}({line})");

                /*
                 * A BREAK THIS PRODUCT CAUSED IS CLEARED HERE, which is what closes issue #7.
                 *
                 * Evaluating anything in a project that will not compile drops it out of design
                 * mode a moment after the evaluation returns. Everything then refuses: writes,
                 * component changes, later evaluations - and the fix for the broken module IS a
                 * write, so the developer could not get out without knowing to reset first.
                 *
                 * Cleared from THE POLL and not from the routes, after two attempts that were not
                 * sound. Resetting on the way out of the evaluation raced the evaluation still
                 * running and turned "Compile error: Expected: identifier" into a bare COM error
                 * seventeen seconds late. Resetting inside the module write route exceeded that
                 * route's own three-second host crossing and turned a clear refusal into a
                 * timeout. This tick is on the host thread on an ORDINARY frame, inside nobody's
                 * budget and racing nothing - which is what both of those wanted and neither had.
                 *
                 * ONLY OUR BREAK. `_immediateLeftItStopped` is set when one of our evaluations
                 * did not RUN and the editor complained, so nothing of the developer's ever
                 * started and there is no session to lose. A developer at their own breakpoint
                 * never matches, and their stop is theirs.
                 */
                if (_immediateLeftItStopped)
                {
                    _immediateLeftItStopped = false;
                    Log.Info("debug: this stop was our own compile error, clearing it");
                    ClearOurOwnBreak();
                }
            }

            var enteredBreak = !_inBreak;
            _inBreak = true;

            // VBE7 moves Win32 keyboard focus onto its covered native VbaWindow whenever execution
            // enters Break Mode or lands on a new stop; return focus to XLIDE's surface immediately
            // so the next F5/F8 or keystroke routes through XLIDE instead of bypassing it.
            if (enteredBreak || poll.StopChanged || poll.ShouldFollowCaret)
            {
                ReclaimStolenFocusIfNeeded();
            }

            /*
             * A RUN STOPPED BY A COMPILE ERROR IS OURS, and this is the only frame that can
             * clear it.
             *
             * A project that will not compile answers every test with the editor's compile box;
             * dismissing it leaves VBA STOPPED, so the `Application.Run` that started the test
             * NEVER RETURNS - and the run's own finally, the flag it clears and the rows it
             * would settle all sit beneath that suspended frame. The pane was left with a row
             * reading "running" for ever and every later run refused as already in flight, for
             * the rest of the session (#10). The evaluator learned this in the same words.
             *
             * THE DISCRIMINATOR IS THE DIALOG, NOT THE MODULE. The first attempt asked whether
             * the stop was inside the generated runner, on the reasoning that nobody can be
             * looking at a module that exists only during a run. It never once matched: a
             * compile error stops at the line the COMPILER named, which is the developer's own
             * module, not the frame that is suspended. What separates this from a developer's
             * breakpoint inside a test - which must never be cleared, and which `tests?
             * action=debug` exists to sit in - is that the guard has just taken a "Compile
             * error" box off the screen.
             *
             * Asked once per run, for issue #6's reason: a reset that was refused will be
             * refused again, and asking every tick is what tore the editor down.
             */
            if (_testsRunning && !_testsBreakCleared && GuardClearedACompileError())
            {
                _testsBreakCleared = true;
                Log.Warn(
                    "tests: the run is stopped behind a compile error, which it cannot "
                        + "return from - clearing it so the run can finish and say why"
                );
                ClearOurOwnBreak();
            }
        }

        catch (Exception ex)
        {
            // Refused while the editor runs the developer's code, and this polls at 150ms, so it
            // is said once per episode rather than seven times a second for the whole run.
            if (!_debugReadFailureLogged)
            {
                _debugReadFailureLogged = true;
                Log.Info($"debug: the execution state could not be read while the editor is busy ({ex.Message})");
            }
        }
    }

    /// <summary>Whether the current episode of unreadable execution state has been reported.</summary>
    private bool _debugReadFailureLogged;

    /// <summary>
    /// Whether this run's stop inside its own scaffolding has already been cleared once.
    ///
    /// Asked once per run, for the reason the evaluator's own recovery is: a reset that was
    /// refused will be refused again, and asking every tick is what turned one stopped project
    /// into a loop that issued Reset, raised its confirmation and tore down panes until the
    /// editor faulted in VBE7.DLL (issue #6).
    /// </summary>
    private bool _testsBreakCleared;

    /// <summary>
    /// Polls remaining before the Design Mode toggle is read back.
    ///
    /// Office refreshes command bar state on its own schedule, so the toggle still reads its old
    /// value on the line after the press. Counted down on the poll, which runs on the host thread
    /// on an ordinary frame and is where every other after-the-fact reading in here happens.
    /// </summary>
    private int _designModePresses;

    /// <summary>Whether that press caught the project stopped, which is a run it threw away.</summary>
    private bool _designModePressedWhileStopped;

    /// <summary>The toggle as it stood before the press, so a press that moved nothing is visible.</summary>
    private bool _designModeBefore;

    /// <summary>
    /// Whether Excel is holding design mode down and will not let go.
    ///
    /// Two states read as design mode and want opposite advice: one the developer pressed, which
    /// the toggle undoes, and one Excel is enforcing because the workbook's macros are disabled,
    /// which it will not. Telling the second to press Design Mode is advice that cannot work.
    /// </summary>
    private bool _designModeStuck;

    /// <summary>
    /// Whether the current stop is one the surface cannot point at, and has already said so.
    ///
    /// A stop the surface is not showing gets NO marker. Drawing one anyway put a current-line
    /// marker on an `Enum` member of a module that had never run (issue #9's photograph), because
    /// the module was named without its workbook and the switch landed on a same-named module in
    /// the other one.
    /// </summary>
    private bool _debugStopUnplaced;

    /// <summary>The stop whose line was last judged executable, so the whole module is split once.</summary>
    private BreakLocation? _markerJudgedFor;

    /// <summary>Whether that line can carry a statement at all - see Core.Editor.Breakpoints.</summary>
    private bool _markerCarries;

    /// <summary>Whether the developer is looking at the Immediate panel.</summary>
    private bool _watchingImmediate;

    /// <summary>
    /// Tracks each panel's own visibility transitions. With two docks the page can show more
    /// than one panel at once, so a message about one panel says nothing about the others -
    /// and only the Immediate mirror costs anything to watch.
    /// </summary>
    private void OnPanelChanged(string name, bool open)
    {
        if (name == "immediate")
        {
            _watchingImmediate = open;

            if (open && !SyncNativeImmediateState() && !_nativeVbeMode)
            {
                EnsureImmediateReaderAttached(resetBaseline: false);
                _immediateReader?.Poll(allowAutoCompact: EffectiveProjectMode() != RunMode);
            }

            UpdatePolling();
        }
    }

    /// <summary>Starts watching the execution state, for a while.</summary>
    private void WatchDebugState(bool immediate = true, bool clearClassExpansions = true)
    {
        if (clearClassExpansions)
        {
            ClearClassLocalExpansions();
        }

        // Twenty seconds of watching. Long enough for a procedure that does some work before it
        // reaches a breakpoint, short enough that a run which never stops does not poll all day.
        _pollsRemaining = (int)(20_000 / DebugPollMilliseconds);
        UpdatePolling();

        if (immediate)
        {
            UpdateDebugState();
        }
    }

    /// <summary>
    /// Sets the poll rate from what is actually being watched, or stops polling.
    ///
    /// Two things want a timer and they want it at different rates. Stepping moves the stopped line
    /// on every keystroke and has to keep up; the Immediate window only has to look live. Neither
    /// runs when nothing is watching, so a host sitting idle is not polled at all.
    /// </summary>
    private void UpdatePolling()
    {
        /*
         * A CLOSE IS WATCHED CLOSELY, BRIEFLY.
         *
         * Closing a tab felt slow and all of the wait was a tick. The window is posted a close,
         * the editor tears it down in about five milliseconds, and the strip then sat until the
         * next poll re-derived the pane picture: the window died at .430 and the tab left at
         * .581, a gap of 151ms against a 150ms poll (measured 2026-08-08).
         *
         * The destroy events cannot be used to shortcut it. They name the pane's CHILD windows,
         * not the pane, so there is nothing in them to match a tracked pane against - which was
         * the first attempt, and it never fired once.
         *
         * So the resync polls that a close already asks for run FAST. It is a handful of ticks
         * over about a tenth of a second, only after a close, and then the interval goes back.
         * Nothing else polls harder and nothing polls harder for longer.
         */
        // THE EMPTY-WORKSPACE TIER NEEDS A WINDOW TO BE EMPTY IN.
        //
        // `_watchingEmpty` says the editor has no panes, which stays true after its window closes:
        // the frame-hide path hides the surface and returns, and the two places that clear the
        // flag both need a pane to do it. So opening Alt+F11 on a workbook with nothing open, then
        // closing the editor and going back to the grid, left the whole project-and-component walk
        // running once a second on Excel's own UI thread for the rest of the session, publishing a
        // tree to a page nobody can see.
        //
        // Gated here rather than by clearing the flag, because the flag is a fact about the
        // WORKSPACE and this is a fact about the WINDOW. Read from the record placement keeps
        // rather than asked of the window: this runs from several places and the answer only
        // changes when placement notices it change, which is where UpdatePolling is called from.
        // THE IDLE TIER WATCHES THE WORKSPACE, and it exists because the tier above it only
        // covers an EMPTY editor. A workbook opened or closed in the host produces no event in
        // here, and with a module open the poll stopped altogether - so the project-count check
        // in PollDebugState, which was written for exactly this in 2026-08-08, never ran while
        // the developer had a module open and was not stepping. Closing a workbook whose
        // modules were never opened left it in the tree, in both panes' file lists, and its
        // tests in the Tests pane, until something unrelated happened (the owner, 2026-08-20).
        //
        // Cheap on purpose: this tick reads a few properties and one name per project (see
        // ComponentShape) where the empty tier walks every project's components. It needs the
        // frame VISIBLE, so an editor window that has gone away is not polled about a tree
        // nobody can see. The comparison is with what the tree last showed, not with the last
        // tick, so whatever changed while it was away is still a difference once it is back.
        var nowTick = Environment.TickCount64;
        var followingHostCaret = _hostCaretFollow.IsFollowing(nowTick);
        var interval = _resyncPanePolls > 0
            || _pendingBreakpointRestores.Count > 0
            || _pendingUserBreakpointToggles.Count > 0
            || _selectionToPutBack is not null
            || _breakpointTogglePostedThisTick
            || _deferredDebugCommands.Count > 0
            || _returnAfterDeferredRestore is not null
            ? ClosingPollMilliseconds
            : _pollsRemaining > 0
                || followingHostCaret
                || _pendingIdleNativeCaretSyncAtMs > 0
                || _designerRunStanding is not null
                || _deferredDesignerMarkup.Count > 0
                || _deferredPublishProperties
                ? DebugPollMilliseconds
                : _watchingImmediate && _frameVisible
                    ? ImmediatePollMilliseconds
                    : _watchingEmpty && _frameVisible
                        ? EmptyWorkspacePollMilliseconds
                        : _frameVisible ? WorkspaceWatchPollMilliseconds : 0;

        _editorSurface?.Poll(interval);
        PerfCounters.Poll(interval);
    }

    /// <summary>
    /// How often the pane picture is re-derived in the moments after a close, until the resync
    /// polls a close asks for are spent. Short because the thing being waited for is a window
    /// teardown that takes about five milliseconds, and the developer is watching a tab they
    /// just asked to go.
    /// </summary>
    private const uint ClosingPollMilliseconds = 16;

    /// <summary>
    /// How often the project tree is refreshed while the editor has no panes. With no panes
    /// there are no window events, and the explorer is the only way the first module gets
    /// opened, so it cannot be allowed to sit stale.
    /// </summary>
    private const uint EmptyWorkspacePollMilliseconds = 1000;

    /// <summary>
    /// How often an otherwise idle editor asks whether the set of open files has changed. One
    /// property read per tick, against the collection the tree and both panes' file lists are
    /// built from; a changed count is the only thing that provokes any further work.
    /// </summary>
    private const uint WorkspaceWatchPollMilliseconds = 1000;

    /// <summary>
    /// Checks that the surface still agrees with the module, and adopts the module when it does
    /// not.
    ///
    /// The module is the source of truth. It can change without the surface having asked: a macro
    /// can rewrite it, an import can replace it, and the editor itself rewrites parts of it. When
    /// that happens the surface is showing something that no longer exists, and every position it
    /// reports is against the wrong text.
    ///
    /// An edit the developer has not finished is never overwritten. Their work outranks a
    /// difference that has not been reconciled yet, and the write that is already scheduled will
    /// reconcile it a moment later.
    /// </summary>
    private void ResyncFromModule() => ResyncFromModule(followHostCaret: false);

    private const long IdleNativeCaretSyncDelayMs = 180;

    /// <summary>Tracks host-initiated native VBE caret jumps across Access/Excel foreground bounces (#686).</summary>
    private readonly HostCaretFollowTracker _hostCaretFollow = new();

    /// <summary>Tick when XLIDE last posted a host-driven caret move to the page (for echo suppression).</summary>
    private long _lastHostCaretSentTickMs;

    /// <summary>Deadline for debounced idle sync of Monaco's caret to the already-active native VBE pane.</summary>
    private long _pendingIdleNativeCaretSyncAtMs;

    /// <summary>True on the prior poll tick while a host-caret follow window was active, to drop back to idle on expiry.</summary>
    private bool _hostCaretFollowWasActive;

    private static HostCaretLocation? ToHostCaret(PaneSelection? selection) =>
        selection is { } sel && !IsEphemeralComponent(sel.Module)
            ? new HostCaretLocation(
                sel.ProjectId,
                sel.Module,
                sel.StartLine,
                sel.StartColumn,
                sel.EndLine,
                sel.EndColumn
            )
            : null;

    private void RecordHostCaretBaselineFromActivePane() =>
        _hostCaretFollow.RecordBaseline(ToHostCaret(ActivePaneSelection()));

    /// <summary>
    /// Mirrors Monaco's settled caret to the ALREADY-ACTIVE native <c>CodePane</c> once the
    /// developer pauses moving the cursor in Design Mode. Never activates or shows another pane
    /// and never runs while edits are unwritten or a host-follow window is active. Keeping VBE7's
    /// selection aligned with Monaco ensures that returning to Access and clicking Build Event on
    /// the same button a second time still registers as a distinct caret move (#686).
    /// </summary>
    private void SyncIdleCaretToActivePane()
    {
        var surface = _editorSurface;

        if (
            _stopped
            || _nativeVbeMode
            || _inBreak
            || surface is null
            || _frame == 0
            || Win32.GetForegroundWindow() != _frame
            || _hostCaretFollow.IsFollowing(Environment.TickCount64)
            || _activeDesignerTab is not null
            || _activeHistoryTab is not null
            || _activePqTab is not null
            || surface.Module is not { } module
            || surface.HasUnwritten(module, surface.Project)
            || EffectiveProjectMode() != DesignMode
        )
        {
            return;
        }

        try
        {
            using var pane = _editor.GetObject("ActiveCodePane");

            if (pane is null)
            {
                return;
            }

            using var codeModule = pane.GetObject("CodeModule");
            using var component = codeModule?.GetObject("Parent");
            var activeName = component?.GetString("Name");

            if (!string.Equals(activeName, module, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            string? activeProjectId = null;

            try
            {
                using var collection = component?.GetObject("Collection");
                using var owner = collection?.GetObject("Parent");
                activeProjectId = owner is null ? null : ProjectReader.Identity(owner).Id;
            }

            catch
            {
                // Unnamed project falls back to name comparison.
            }

            if (
                _shownProject is not null
                && activeProjectId is not null
                && !string.Equals(activeProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
            )
            {
                return;
            }

            var lineCount = codeModule?.GetInt32("CountOfLines") ?? 0;

            if (lineCount < 1)
            {
                return;
            }

            var startLine = Math.Clamp(
                MapSurfaceLineToNativeIfDeferred(_shownProject, surface.Project, module, surface.CaretLine),
                1,
                lineCount
            );
            var endLine = Math.Clamp(
                MapSurfaceLineToNativeIfDeferred(_shownProject, surface.Project, module, surface.CaretEndLine),
                startLine,
                lineCount
            );
            var (vbeStartCol, vbeEndCol) = ToVbeByteSelection(
                pane,
                startLine,
                surface.CaretColumn,
                endLine,
                surface.CaretEndColumn
            );

            Span<int> existing = stackalloc int[4];
            pane.InvokeInt32s("GetSelection", existing);

            if (
                existing[0] != startLine
                || existing[1] != vbeStartCol
                || existing[2] != endLine
                || existing[3] != vbeEndCol
            )
            {
                pane.Invoke("SetSelection", startLine, vbeStartCol, endLine, vbeEndCol);
            }

            _hostCaretFollow.RecordBaseline(
                new HostCaretLocation(
                    activeProjectId ?? _shownProject,
                    module,
                    startLine,
                    Math.Max(1, surface.CaretColumn),
                    endLine,
                    Math.Max(1, surface.CaretEndColumn)
                )
            );
        }

        catch (Exception ex)
        {
            Log.Verbose($"caret: idle sync skipped ({ex.GetType().Name})");
        }
    }

    /// <summary>
    /// The resync, and with <paramref name="followHostCaret"/> the caret as well: when the
    /// editor's own caret moved while the developer was in the host, the surface follows both the
    /// target module (if the host switched active panes) and the exact caret line/column. Access
    /// leaves the caret inside the event handler it added or navigated to (#254, #686).
    /// </summary>
    private void ResyncFromModule(bool followHostCaret)
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        var nowTick = Environment.TickCount64;
        var switchedModule = false;
        var showingNonCodeTab = _activeDesignerTab is not null
            || _activeHistoryTab is not null
            || _activePqTab is not null;

        // Check live mode rather than only the prior tick's `_inBreak`: dismissing a compile
        // error box returns foreground to the frame before UpdateDebugState() has polled Break
        // Mode, and host-caret following must never switch tabs or steal ActiveCodePane from a
        // fresh Break Mode stop (for example in XlideImmediateScratch).
        var canFollowHostCaret = followHostCaret
            && !_inBreak
            && !_nativeVbeMode
            && EffectiveProjectMode() == DesignMode;

        // If the host switched ActiveCodePane to a different module (for example Access Build
        // Event opening a Form module for the first time before or without a pane WinEvent),
        // switch the surface to that module before adopting text and placing the caret (#686).
        // Uses read-only PeekModuleSwitch so Evaluate() below still sees the caret move.
        if (canFollowHostCaret)
        {
            var initialActive = ToHostCaret(ActivePaneSelection());

            if (
                _hostCaretFollow.PeekModuleSwitch(initialActive, surface.Module, _shownProject, nowTick) is {
                } switchTarget
            )
            {
                surface.FlushEdits();
                _activeDesignerTab = null;
                _activeHistoryTab = null;
                _activePqTab = null;
                showingNonCodeTab = false;
                _lastHostCaretSentTickMs = nowTick;
                ShowModuleInSurface(switchTarget.Module, switchTarget.ProjectId);
                switchedModule = true;
            }
        }

        // Every live document is compared, not just the active one: a macro can rewrite a
        // module whose tab sits in a background group, and that model must not drift. Project
        // identities resolve once per workbook rather than once per document - the resolve
        // walks the project collection, and this runs on every pane follow.
        Dictionary<string, string?>? identities = null;
        var adopted = false;

        foreach (var (module, project) in surface.OpenDocuments)
        {
            // An edit the developer has not finished is never overwritten. Per document: a
            // sibling tab's typing does not freeze this one's resync.
            if (surface.HasUnwritten(module, project))
            {
                continue;
            }

            try
            {
                var displayKey = (project ?? string.Empty).ToLowerInvariant();
                identities ??= new(StringComparer.Ordinal);

                if (!identities.TryGetValue(displayKey, out var projectId))
                {
                    projectId = project is null ? _shownProject : ProjectIdFromDisplay(project);
                    identities[displayKey] = projectId;
                }

                using var found = FindComponent(module, projectId, out _);
                var stored = found is null ? null : ProjectReader.ReadSource(found);

                if (stored is null)
                {
                    continue;
                }

                // Against what the module said last time, not against the surface. The two
                // differ by the editor's own reformatting from the moment anything is written,
                // and that difference is not a change anybody made.
                var key = WrittenKey(module, project);

                if (_writtenModules.TryGetValue(key, out var baseline) && baseline == stored)
                {
                    continue;
                }

                Log.Info($"resync: {module} changed outside the surface, adopting the module");
                _writtenModules[key] = stored;
                surface.Sync(module, project, stored);
                adopted = true;
            }

            catch (Exception ex)
            {
                Log.Error($"resync: {module} could not be compared with the module", ex);
            }
        }

        // After the text, so the caret lands in the text it was put in. Whether or not anything
        // was adopted: the host also points at a handler that already exists, and writes
        // nothing to do it. Uses module-scoped Select() so pendingCaret guarantees the landing
        // hits the right document even across async tab activation or initial page load (#686).
        if (canFollowHostCaret && surface.Module is { } shown)
        {
            var current = ToHostCaret(ActivePaneSelection());
            var decision = _hostCaretFollow.Evaluate(
                current,
                shown,
                _shownProject,
                showingNonCodeTab,
                surface.HasUnwritten(shown, surface.Project),
                nowTick
            );

            if (decision.Kind == HostCaretFollowActionKind.MoveCaret && decision.Target is { } target)
            {
                if (showingNonCodeTab)
                {
                    _activeDesignerTab = null;
                    _activeHistoryTab = null;
                    _activePqTab = null;
                    ShowModuleInSurface(shown, _shownProject);
                    switchedModule = true;
                }

                Log.Info(
                    $"resync: the host moved its caret to {target.StartLine},{target.StartColumn} in {shown}; following it"
                );
                _lastHostCaretSentTickMs = Environment.TickCount64;
                _pendingIdleNativeCaretSyncAtMs = 0;
                surface.Select(
                    shown,
                    surface.Project,
                    target.StartLine,
                    target.StartColumn,
                    target.EndLine,
                    target.EndColumn
                );
            }
        }

        if (adopted || switchedModule)
        {
            InvalidateWorkbookSavedCache();
            PublishModules();

            if (adopted)
            {
                _analysis?.Reanalyse();
            }
        }
    }

    /// <summary>
    /// What the editor holds, cheaply enough to ask on every tick: per project, in the editor's
    /// order, how many components it has and the name of the LAST one. The editor appends a new
    /// component at the end - sheets and modules alike, measured 2026-09-22 - so an add moves
    /// both, a removal moves the count, and a removal followed by an add moves the name. A few
    /// property reads and one name per project, where the tree's own walk reads every
    /// component: this runs on every tick, and its answer is almost always "the same as last
    /// time".
    ///
    /// What it cannot see is a component renamed in place that is not the last one. The
    /// analysis pass notices that, the next time the project's text moves.
    ///
    /// Null when the editor will not say, and while the Immediate window's scratch module is
    /// standing: a shape with this product's own temporary module in it is not the developer's
    /// project, and the evaluation catches the panes up itself when it is done.
    ///
    /// NULL WHILE CODE IS RUNNING, and the order matters: the mode is asked before the component
    /// list is touched. A tick only reaches here during a run by being delivered from inside it
    /// - a DoEvents, a MsgBox, or the editor's own pump inside a Remove or an Import the code is
    /// making - and in that last case the list is mid-change. Reading it then is the VBE7 access
    /// violation CodePaneTracker.Hold exists for. The first tick after the run catches up.
    /// </summary>
    private string? ComponentShape()
    {
        try
        {
            using var projects = _editor.GetObject("VBProjects");
            var projectCount = projects?.GetInt32("Count") ?? 0;
            var shape = new System.Text.StringBuilder().Append(projectCount);

            for (var i = 1; i <= projectCount; i++)
            {
                using var project = projects!.GetItem(i);

                // Nothing inside a locked project can change where the tree can see it.
                if (project is null)
                {
                    shape.Append("|-");
                    continue;
                }

                var identity = ProjectReader.Identity(project).Id;

                if (ProjectReader.IsLocked(project))
                {
                    shape
                        .Append('|')
                        .Append(identity)
                        .Append(":-");
                    continue;
                }

                if (project.GetInt32("Mode") == RunMode)
                {
                    return null;
                }

                using var components = project.GetObject("VBComponents");
                var count = components?.GetInt32("Count") ?? 0;
                string? last = null;

                if (count > 0)
                {
                    using var component = components!.GetItem(count);
                    last = component?.GetString("Name");
                }

                if (IsEphemeralComponent(last))
                {
                    return null;
                }

                shape
                    .Append('|')
                    .Append(identity)
                    .Append(':')
                    .Append(count)
                    .Append(':')
                    .Append(last);
            }

            return shape.ToString();
        }

        catch (Exception)
        {
            // The editor refuses while it is busy. The next tick asks again.
            return null;
        }
    }

    /// <summary>
    /// The shape of what the tree was last built from (see <see cref="ComponentShape"/>).
    /// Written by every publish of the tree, so the watch only ever reacts to a change the tree
    /// has not been shown - never to one a gesture in here has already republished for.
    /// </summary>
    private string? _publishedShape;

    /// <summary>One tick of the execution watch.</summary>
    private void PollDebugState()
    {
        // Stamped per TICK, not per configuration change: this is the pulse the xlide api
        // reports, and it should mean "the host thread ran our periodic work just now".
        // Note the honest limit - an idle editor stops polling altogether, so an old
        // heartbeat means blocked only while something should be watching (see doctor).
        PerfCounters.Beat();
        using var activityScope = HostActivity.Enter("pollDebugState");
        KeepGhostPalettesOffScreen();

        // Never re-enter VBE COM or UIA on the host UI thread while ImmediateReader.Evaluate is
        // synchronously inside SendMessage(WM_KEYDOWN) or pumping a VBE error dialog (#551).
        if (_immediateReader is { IsEvaluating: true })
        {
            return;
        }

        WatchNativeUnlockPrompt();
        SyncNativeImmediateState();

        if (!PumpPendingBreakpointRestore())
        {
            PutBackMovedSelection();
            _breakpointTogglePostedThisTick = false;

            if (_returnAfterDeferredRestore is { } back)
            {
                _returnAfterDeferredRestore = null;
                GoTo(back.Component, back.Line, back.Column, DisplayFromProjectId(back.ProjectId));
            }

            if (_deferredDebugCommands.Count > 0)
            {
                if (CallStackReader.IsProbing || _ghostReaders?.IsReadInFlight() == true)
                {
                    return;
                }

                var deferred = _deferredDebugCommands.Dequeue();
                UpdatePolling();
                _executingDeferredDebugCommand = true;

                try
                {
                    ExecuteEditorCommand(deferred.Command, deferred.SkipDesignerApply);
                }

                finally
                {
                    _executingDeferredDebugCommand = false;
                }

                return;
            }
        }

        /*
         * THE IDLE TIER IS A WORKSPACE WATCH, NOT A DEBUG POLL, and everything below this is
         * the debug poll.
         *
         * The tick that only exists to notice a file opening or closing was landing in the
         * whole of PollDebugState: PublishModules, whose own comment says the pane walk is
         * several invokes per open pane plus a Workbooks find per workbook EVERY TICK, and
         * UpdateDebugState after it. Measured on an editor with nothing happening: 241 KB/s of
         * allocation on Excel's own UI thread, against 4 KB/s with the editor window shut -
         * a second-by-second cost this tier never meant to buy, and one the empty-workspace
         * tier above was always careful about (2026-08-20).
         *
         * So the idle tier asks its one question and leaves. The heartbeat is stamped first,
         * because the doctor reads it to mean "the host thread ran our periodic work".
         */
        var pollNowMs = Environment.TickCount64;
        var followingHostCaretNow = _hostCaretFollow.IsFollowing(pollNowMs);

        if (!_nativeVbeMode && !_inBreak)
        {
            if (followingHostCaretNow)
            {
                _hostCaretFollowWasActive = true;
                ResyncFromModule(followHostCaret: true);
            }

            else if (_hostCaretFollowWasActive)
            {
                _hostCaretFollowWasActive = false;
                UpdatePolling();
            }

            if (
                !followingHostCaretNow
                && _pendingIdleNativeCaretSyncAtMs > 0
                && pollNowMs >= _pendingIdleNativeCaretSyncAtMs
            )
            {
                _pendingIdleNativeCaretSyncAtMs = 0;
                SyncIdleCaretToActivePane();
                UpdatePolling();
            }
        }

        if (
            _resyncPanePolls == 0
            && _pollsRemaining == 0
            && !followingHostCaretNow
            && _pendingIdleNativeCaretSyncAtMs == 0
            && !_watchingEmpty
            && _designerRunStanding is null && _deferredDesignerMarkup.Count == 0 && !_deferredPublishProperties
        )
        {
            if (_watchingImmediate && !_nativeImmediateOpen && !_nativeVbeMode)
            {
                if (_immediateReader is null)
                {
                    EnsureImmediateReaderAttached(resetBaseline: false, throttled: true);
                }

                _immediateReader?.Poll(allowAutoCompact: EffectiveProjectMode() != RunMode);
            }

            WatchOpenProjects();
            WatchSavedStateOnIdle();
            return;
        }

        // Every other tier asks the same question first. These are the ticks a Run or a step
        // arms, and a sheet added by the code that just ran is the case the watch exists for.
        WatchOpenProjects();

        // While the editor has no panes, WatchOpenProjects above already republishes on any
        // component or project change; only force a publish here if no tree has been published yet.
        if (_watchingEmpty)
        {
            if (_publishedShape is null)
            {
                PublishProjects();
            }

            AdoptOpenModuleIfEmpty();
        }

        if (!_nativeImmediateOpen && !_nativeVbeMode)
        {
            if (_immediateReader is null && _watchingImmediate)
            {
                EnsureImmediateReaderAttached(resetBaseline: false, throttled: true);
            }

            _immediateReader?.Poll(allowAutoCompact: EffectiveProjectMode() != RunMode);
        }

        /*
         * THE TITLE BAR IS NOT RE-ASSERTED HERE, and that is deliberate.
         *
         * The caption is taken over at start-up and retaken on every rename of the frame window.
         * On 2026-08-07 it was seen back to "Microsoft Visual Basic for Applications -
         * DebugFixture.xlsm" mid-session, and a re-apply was briefly added to this poll to cover
         * it. It was removed again for two reasons, both worth keeping written down.
         *
         * It did not work: this poll STOPS WHEN THE EDITOR IS IDLE, by design, so a caption
         * overwritten while nothing else is happening stays overwritten. Proved by overwriting it
         * by hand on the very window the chrome owns, and finding the editor's own name still
         * there three seconds later. And a poll is the wrong shape for this regardless: the
         * caption changes at a known moment and belongs on that moment's event, not on a tick
         * that has to keep asking a question whose answer is almost always no.
         *
         * WHERE A NEXT ATTEMPT SHOULD START, since one afternoon was already lost to a wrong
         * turn here: it is NOT established whether the name-change event arrives. The tracker
         * handles renames and then returns BEFORE the line that logs window events, so the log
         * contains no rename lines whether or not any were delivered. Reading that emptiness as
         * "the event never comes" is the mistake to avoid; instrument the handler itself.
         */

        // A stale pane picture is retried here, because the editor that refused it also stopped
        // producing trustworthy window events. Success fires the tracker's Changed, which is what
        // catches the tab strip up with everything that happened while the editor was busy.
        //
        // A close ALSO republishes the module list outright, because the tracker cannot see
        // this change: it only ever holds the pane windows it can match - the active one, in
        // practice - so closing a HIDDEN pane leaves its picture identical, Changed never
        // fires, and the strip kept showing the closed module's tab ("the tab X doesn't close
        // it if it's not focused", 2026-08-04, the real mechanism at last). The strip's truth
        // is the object model's open list; after a close it is re-read and re-sent, and the
        // page skips the rebuild when nothing actually changed.
        if (_resyncPanePolls > 0)
        {
            _resyncPanePolls--;
            _codePanes?.Refresh();

            // The fast interval belongs to these polls and to nothing else, so it is given back
            // the moment the last one is spent rather than on the next unrelated event.
            if (_resyncPanePolls == 0)
            {
                UpdatePolling();
            }
        }

        else if (_codePanes is { Stale: true })
        {
            _codePanes.Refresh();
        }

        // Every tick, not only the resync ones: a save made on the host's side of the fence -
        // Excel's own Ctrl+S, an autosave - flips the dirty flags with no event we hear, and
        // the dots must follow. The change-key inside makes an unchanged strip send NO MESSAGE,
        // but the work before the key is not "a read": the pane walk is several invokes per
        // open pane and the dirty flags cost a Workbooks find per distinct workbook, every
        // tick, because the key contains those flags. perf().publishUs is the measured cost.
        PublishModules();

        UpdateDebugState();

        // Watching continues for as long as execution is stopped, because the developer is about
        // to step and every step moves the marker.
        if (_inBreak)
        {
            _pollsRemaining = (int)(20_000 / DebugPollMilliseconds);
            return;
        }

        if (--_pollsRemaining <= 0)
        {
            _pollsRemaining = 0;
            UpdatePolling();
        }
    }

    /// <summary>
    /// The one question the idle tier exists to ask: has what the editor holds changed since
    /// the tree was built? Asked of <see cref="ComponentShape"/>, and a change in it is the only
    /// thing that provokes any further work.
    ///
    /// A WORKBOOK THAT APPEARS WHILE A MODULE IS OPEN USED TO NEVER APPEAR. The republish for
    /// an empty editor is gated on having no panes, so the tree followed the project set only
    /// until the first module was opened; after that a workbook opened alongside was absent
    /// from the explorer entirely - no row, no modules, no route to its code (2026-08-08). The
    /// pane tracker cannot cover it either: it watches code pane WINDOWS, and a workbook
    /// nobody has opened a module in has none.
    ///
    /// AND A SHEET ADDED BY RUNNING CODE NEVER APPEARED EITHER, because the question was only
    /// ever the project COUNT. `ThisWorkbook.Sheets.Add` run with F5, or from a button, or on
    /// Excel's own timer, gives the workbook a document module and moves no text, so nothing
    /// asked: the sheet stayed out of the tree until the developer typed, and the typing's pass
    /// happened to notice (#28, 2026-09-22). The Immediate window was the one route that
    /// worked, because an evaluation asks for a pass when it is done.
    /// </summary>
    private void WatchOpenProjects()
    {
        // Our own temporary modules come and go inside the first two, and each one catches the
        // panes up itself when it finishes; a tick can land inside one - a line or a test that
        // lets messages through - and must not take them for the developer's. The third is this
        // product inside a Remove or an Import of its own, where the editor pumps messages with
        // the component list mid-change, and the gesture republishes when it is done.
        if (_immediateEvaluationBusy || _testsRunning || _codePanes is { IsHeld: true })
        {
            return;
        }

        FollowComponentChanges();
    }

    /// <summary>
    /// Compares what the editor holds with what the tree was built from and, when they differ,
    /// brings along everything that follows a component change: the tree, the tab strip, the
    /// Properties panel and the analyzer, which a new sheet gives a new name to resolve. The
    /// same reaction a component added from the surface gets. Answers whether it reacted.
    /// </summary>
    private bool FollowComponentChanges()
    {
        var shape = ComponentShape();

        if (shape is null || shape == _publishedShape)
        {
            return false;
        }

        var before = _publishedShape;

        // Taken before the reaction, so a publish that fails is not retried on every tick. The
        // next change is what asks again.
        _publishedShape = shape;

        if (before is null)
        {
            // The first look, not a change: nothing has been published to differ from.
            PublishProjects();
            return false;
        }

        Log.Info($"explorer: the components went {before} to {shape}, republishing");
        ComponentsChanged();
        return true;
    }

    /// <summary>Releases any active UIA reader attached to the native Immediate window.</summary>
    private void DetachImmediateReader()
    {
        if (_immediateReader is null)
        {
            return;
        }

        _immediateReader.Dispose();
        _immediateReader = null;
    }

    /// <summary>
    /// Starts reading the Immediate window, its handle already worked out - by caption match
    /// normally, by the visibility diff as the fallback. The window keeps its handle once
    /// hidden, which is what makes it readable afterwards.
    /// </summary>
    private void AttachImmediateReader(nint window, bool resetBaseline = true)
    {
        if (window == 0 || _nativeImmediateOpen || _nativeVbeMode)
        {
            return;
        }

        // Always dispose any previous UIA reader before attaching a new one so COM handles do
        // not leak across native Immediate pop-out/close cycles (#551).
        DetachImmediateReader();

        _immediateReader = ImmediateReader.Create(window);

        if (_immediateReader is null)
        {
            Log.Info("immediate: Debug.Print output cannot be read on this host");
            return;
        }

        // At start-up, whatever the window already holds is from before this session and is not
        // news. On a later retry, keep the baseline empty so Debug.Print output written during
        // this session is not dropped (#304).
        if (resetBaseline)
        {
            _immediateReader.Reset();
        }

        _immediateReader.Appended = OnDebugOutput;

        Log.Info($"immediate: reading Debug.Print from window 0x{window:X}");
    }

    private long _lastImmediateAttachAttemptTicks;

    /// <summary>
    /// Retries attaching the Immediate reader if start-up missed the native window (for example,
    /// on a fresh Office start where the Immediate window was not yet realised). Realises and
    /// hides the native Immediate window via the VBE object model if its HWND is still absent.
    /// </summary>
    private void EnsureImmediateReaderAttached(bool resetBaseline, bool throttled = false)
    {
        if (_immediateReader is not null || _nativeImmediateOpen || _nativeVbeMode)
        {
            return;
        }

        var now = Environment.TickCount64;

        if (throttled && now - _lastImmediateAttachAttemptTicks < 2000)
        {
            return;
        }

        _lastImmediateAttachAttemptTicks = now;

        if (_immediateCaption is { Length: > 0 } caption)
        {
            var handle = CodePaneTracker.FindImmediateWindowByCaption(caption);

            if (handle != 0)
            {
                AttachImmediateReader(handle, resetBaseline);

                if (_immediateReader is not null)
                {
                    Log.Info("immediate: reader attached on retry");
                    return;
                }
            }
        }

        try
        {
            const int immediateWindow = 5;
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);

                if (window is not null && window.GetInt32("Type") == immediateWindow)
                {
                    HideImmediateWindow(window, resetBaseline);

                    if (_immediateReader is not null)
                    {
                        Log.Info("immediate: reader attached after realising native Immediate window");
                    }

                    return;
                }
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"immediate: retry attach failed ({ex.GetType().Name}: {ex.Message})");
        }
    }

    /// <summary>
    /// Clears the hidden native Immediate window when the developer clears XLIDE's Immediate
    /// panel, preventing VBE7's 200-line ring buffer from saturating with identical output lines.
    /// </summary>
    private void ClearNativeImmediate()
    {
        if (
            SyncNativeImmediateState()
            || _nativeVbeMode
            || _immediateReader is { IsEvaluating: true }
            || EffectiveProjectMode() == RunMode
        )
        {
            return;
        }

        if (_immediateReader is null)
        {
            EnsureImmediateReaderAttached(resetBaseline: false);
        }

        _immediateReader?.Clear();
    }

    /// <summary>
    /// Flushes pending Debug.Print output and clears the hidden native Immediate window when it
    /// approaches VBE7's 200-line rollover limit before launching execution.
    /// </summary>
    private void PrepareNativeImmediateBeforeExecution()
    {
        if (
            SyncNativeImmediateState()
            || _nativeVbeMode
            || _immediateReader is not { IsEvaluating: false } reader
            || EffectiveProjectMode() == RunMode
        )
        {
            return;
        }

        reader.Poll(allowAutoCompact: false);

        if (Xlide.Vbe.Core.Editor.ImmediateTranscript.ShouldCompactBeforeExecution(reader.SeenLineCount))
        {
            reader.Clear();
        }
    }

    /// <summary>
    /// Shows what Debug.Print wrote.
    ///
    /// Split into lines rather than shown as one block, because the panel is a log and each line
    /// is one thing the developer's code said.
    /// </summary>
    private void OnDebugOutput(string text, bool previousEndedWithNewline)
    {
        // While the native Immediate window (or native VBE) is open directly, the developer may
        // type in it interactively; do not mirror partial keystrokes as broken lines into XLIDE.
        if (SyncNativeImmediateState() || _nativeVbeMode)
        {
            return;
        }

        foreach (var line in Xlide.Vbe.Core.Editor.ImmediateTranscript.SplitLines(text, previousEndedWithNewline))
        {
            // Never mirror XLIDE's own internal evaluation sentinel lines back into the panel (#551).
            if (Xlide.Vbe.Core.Editor.ImmediateTranscript.ContainsInternalMarker(line))
            {
                Log.Verbose("immediate: suppressed internal evaluation sentinel line");
                continue;
            }

            // Logged as well as shown, because whether capture is working at all is the
            // question a support log has to be able to answer.
            Log.Info($"immediate: captured '{(line.Length > 80 ? line[..80] : line)}'");

            if (Volatile.Read(ref _silentImmediateReads) == 0)
                _editorSurface?.ShowImmediateResult(line, failed: false);
        }
    }

    /// <summary>
    /// The addresses the page is allowed to have opened.
    ///
    /// This is a list rather than a check on the scheme or the host because the page asks for the
    /// opening and the page is the part of this product most exposed to whatever it renders. An
    /// allowed HOST would let anything under it through; an allowed ADDRESS lets through only what
    /// is written on this line, so the worst a page that has been talked into asking can do is ask
    /// for one of the developer's own sponsorship pages.
    /// </summary>
    private static readonly string[] OpenableAddresses = [
        "https://github.com/sponsors/WilliamSmithEdward",
        "https://www.paypal.com/donate/?business=ML855BRLNR838&no_recurring=0&item_name=VBA+has+always+treated+me+well.+It+was+how+I+first+grew+professional+as+a+programmer%2C+I%27m+happy+to+show+it+some+love+%E2%9D%A4%EF%B8%8F&currency_code=USD",
        "https://cash.app/$williamesmithjcil",
        "https://github.com/WilliamSmithEdward/xlide_vbide/blob/main/locales/README.md",
        "https://github.com/WilliamSmithEdward/xlide_vbide/issues"
    ];

    /// <summary>
    /// Opens an address in whatever browser the machine uses, if it is one of the allowed product URLs above.
    ///
    /// The surface is a page that is not allowed to navigate anywhere, so a link on it would look
    /// like a link and do nothing. The host has no such restriction, and this is the one thing it
    /// opens.
    /// </summary>
    private void OpenExternal(string url)
    {
        if (!Array.Exists(OpenableAddresses, allowed => string.Equals(allowed, url, StringComparison.Ordinal)))
        {
            Log.Info($"external: refused an address that is not one of ours ({url.Length} characters)");
            return;
        }

        var result = Win32.ShellExecute(0, "open", url, null, null, Win32.ShowNormal);

        if ((long)result <= Win32.ShellExecuteFailure)
        {
            Log.Error($"external: the shell would not open the address (result {(long)result})");
            _editorSurface?.Notify(
                "That address could not be opened. You can copy the repository address from the About dialog."
            );
            return;
        }

        Log.Info("external: opened an allowed external address");
    }

    /*
     * The undeclared-variable filter that stood here (2026-08-13, one day) is gone on purpose:
     * the analyzer's worker carries host-supplied designer members now (xlide_vscode#18), so a
     * control resolves where the finding is MADE rather than being swallowed after. Worth
     * remembering why the filter could not stay: it also swallowed a genuinely undeclared name
     * that happened to match a control, which the analyzer now reports truthfully.
     */

    /// <summary>
    /// The designer tabs the editor has open, in opening order, keyed by PROJECT ID rather
    /// than display name so a workbook whose display changes (unsaved numbering, save-as)
    /// keeps its tab. This list is product state, not a mirror: the native editor holds no
    /// designer window for these - KeepDesignerDown is the standing contract, because a live
    /// designer window summons the Toolbox and a save while one exists restores it on open.
    /// The pane half of the published strip mirrors the host; this half IS the truth, which
    /// is the one designated exception to the mirror (docs/userform-designer.md).
    /// </summary>
    private readonly List<(string Module, string ProjectId)> _designerTabs = [];

    /// <summary>The designer tab holding the active slot, when one is.</summary>
    private (string Module, string ProjectId)? _activeDesignerTab;

    /// <summary>
    /// The native (module, project) pair the last publish saw. When it moves, the developer
    /// acted in the native editor or a code activation landed, and either way the code pane
    /// takes the active slot back from any designer tab that held it.
    /// </summary>
    private (string? Module, string? Project) _lastNativeActive;

    // ---- Break-Mode full Call Stack state (#560, #573) ----

    private readonly BreakStopTracker _breakStop = new();
    private readonly List<SurfaceCallStackFrame> _callStackFrames = [];
    private readonly List<int?> _callStackNativeLines = [];
    private BreakLocation? _lastCallStackStopKey;
    private bool _selectingCallStackFrame;

    private void RefreshCallStackDisplayLines(bool forcePublish = false, int? activeIndexOverride = null)
    {
        if (!_inBreak || _callStackFrames.Count == 0 || _editorSurface is not { } surface)
        {
            return;
        }

        var changed = false;

        for (var i = 0; i < _callStackFrames.Count && i < _callStackNativeLines.Count; i++)
        {
            if (_callStackNativeLines[i] is not { } nativeLine || nativeLine < 1)
            {
                continue;
            }

            var frame = _callStackFrames[i];

            if (string.IsNullOrEmpty(frame.Module))
            {
                continue;
            }

            var projId = i == 0
                && _breakStop.TrueStop is { } stop
                && string.Equals(stop.Module, frame.Module, StringComparison.OrdinalIgnoreCase)
                ? stop.ProjectId
                : ProjectIdFromDisplay(frame.Project);
            var mappedLine = MapSurfaceLineIfDeferred(projId, frame.Project, frame.Module, nativeLine);

            if (frame.Line != mappedLine)
            {
                _callStackFrames[i] = frame with { Line = mappedLine };
                changed = true;
            }
        }

        if (!changed && !forcePublish)
        {
            return;
        }

        var activeIdx = activeIndexOverride ?? Math.Clamp(_breakStop.ViewingFrameIndex, 0, _callStackFrames.Count - 1);
        var fullChain = string.Equals(_settings.CallStackMode, "fullChain", StringComparison.OrdinalIgnoreCase)
            && _callStackFrames.Count > 1;
        surface.ShowCallStack(stopped: true, [.. _callStackFrames], activeIndex: activeIdx, fullChain: fullChain);
    }

    private void AdjustCallStackNativeLinesAfterCommit(
        string? projectDisplay,
        string moduleName,
        string baseline,
        string updated
    )
    {
        for (var i = 0; i < _callStackFrames.Count && i < _callStackNativeLines.Count; i++)
        {
            if (_callStackNativeLines[i] is not { } nativeLine || nativeLine < 1)
            {
                continue;
            }

            var frame = _callStackFrames[i];

            if (
                !string.Equals(frame.Module, moduleName, StringComparison.OrdinalIgnoreCase)
                || (projectDisplay is not null
                    && frame.Project is not null
                    && !string.Equals(frame.Project, projectDisplay, StringComparison.OrdinalIgnoreCase))
            )
            {
                continue;
            }

            _callStackNativeLines[i] = Core.Editor.BreakModeEditPlan.MapLine(baseline, updated, nativeLine);
        }
    }

    private int MapSurfaceLineIfDeferred(string? projectId, string? projectDisplay, string moduleName, int nativeLine)
    {
        if (nativeLine < 1 || string.IsNullOrEmpty(moduleName) || _editorSurface is not { } surface)
        {
            return nativeLine;
        }

        var resolvedDisplay = projectDisplay ?? DisplayFromProjectId(projectId);

        if (!surface.TryGetPendingDocText(moduleName, resolvedDisplay, out var pendingText))
        {
            return nativeLine;
        }

        var resolvedProjectId = projectId ?? ProjectIdFromDisplay(resolvedDisplay);
        return MapDeferredBreakStopLine(resolvedProjectId, moduleName, nativeLine, pendingText);
    }

    private int MapSurfaceLineToNativeIfDeferred(
        string? projectId,
        string? projectDisplay,
        string moduleName,
        int surfaceLine
    )
    {
        if (!_inBreak || surfaceLine < 1 || string.IsNullOrEmpty(moduleName) || _editorSurface is not { } surface)
        {
            return surfaceLine;
        }

        var resolvedDisplay = projectDisplay ?? DisplayFromProjectId(projectId);

        if (!surface.TryGetPendingDocText(moduleName, resolvedDisplay, out var pendingText))
        {
            return surfaceLine;
        }

        var baseline = surface.NativeBaselineOf(moduleName, resolvedDisplay);

        if (baseline is null)
        {
            var key = WrittenKey(moduleName, resolvedDisplay);

            if (
                !_breakNativeBaselines.TryGetValue(key, out baseline) && !_writtenModules.TryGetValue(key, out baseline)
            )
            {
                return surfaceLine;
            }
        }

        return Core.Editor.BreakModeEditPlan.MapLine(pendingText, baseline, surfaceLine, preferExecutable: false);
    }

    private void SyncCurrentLineForShownModule()
    {
        if (!_inBreak)
        {
            return;
        }

        var drawnLine = _breakStop.CurrentLineForShownModule(_shownProject, _editorSurface?.Module, _markerCarries);

        if (drawnLine is { } nativeStopLine && _breakStop.TrueStop is { } stopForMap)
        {
            drawnLine = MapSurfaceLineIfDeferred(stopForMap.ProjectId, null, stopForMap.Module, nativeStopLine);
        }

        _editorSurface?.ShowCurrentLine(drawnLine);
        RefreshCallStackDisplayLines();
    }

    private void NoteBreakSurfaceNavigation(string? projectId, string component, int line)
    {
        if (!_inBreak)
        {
            return;
        }

        _breakStop.NoteSurfaceNavigation(new BreakLocation(projectId ?? _shownProject, component, Math.Max(1, line)));
        SyncCurrentLineForShownModule();
    }

    private void RevealTrueBreakStop()
    {
        if (!_inBreak || _breakStop.TrueStop is not { } stop || _editorSurface is not { } surface)
        {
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

        var switchedModule = !string.Equals(stop.Module, surface.Module, StringComparison.OrdinalIgnoreCase)
            || !string.Equals(stop.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase);

        if (switchedModule)
        {
            ShowModuleInSurface(stop.Module, stop.ProjectId);
        }

        if (switchedModule || leavingNonCodeTab)
        {
            PublishModules();
        }

        _breakStop.NoteCallStackFrameJump(0, stop);
        var surfaceStopLine = MapSurfaceLineIfDeferred(stop.ProjectId, null, stop.Module, stop.Line);
        surface.Select(stop.Module, DisplayFromProjectId(stop.ProjectId), surfaceStopLine, 1, surfaceStopLine, 1);
        SyncCurrentLineForShownModule();

        if (_callStackFrames.Count > 0)
        {
            surface.ShowCallStack(
                stopped: true,
                [.. _callStackFrames],
                activeIndex: 0,
                fullChain: string.Equals(_settings.CallStackMode, "fullChain", StringComparison.OrdinalIgnoreCase)
            );
        }
    }

    private void SyncFullCallStackActiveFrameForNativeJump(
        string? projectId,
        string moduleName,
        string? procedureName,
        int line
    )
    {
        if (
            _editorSurface is not { } surface
            || _callStackFrames.Count <= 1
            || string.IsNullOrWhiteSpace(procedureName)
            || !string.Equals(_settings.CallStackMode, "fullChain", StringComparison.OrdinalIgnoreCase)
        )
        {
            return;
        }

        var matchedIndex = -1;

        for (var i = 0; i < _callStackFrames.Count; i++)
        {
            var candidate = _callStackFrames[i];

            if (
                !candidate.IsNavigable
                || !string.Equals(candidate.Module, moduleName, StringComparison.OrdinalIgnoreCase)
                || !string.Equals(candidate.Procedure, procedureName, StringComparison.OrdinalIgnoreCase)
            )
            {
                continue;
            }

            if (matchedIndex >= 0)
            {
                // Recursive call chain has multiple frames with the same Module.Procedure; avoid
                // guessing the wrong recursion depth while still keeping frame 0 untouched.
                return;
            }

            matchedIndex = i;
        }

        if (matchedIndex < 0)
        {
            return;
        }

        var frameChanged = matchedIndex != _breakStop.ViewingFrameIndex;
        _breakStop.SetViewingFrameIndex(matchedIndex);

        if (frameChanged)
        {
            ClearBreakHoverCache();
            ClearClassLocalExpansions();
            _ghostReaders?.ClearLocalsReadings();
            _ghostReaders?.SetLocalsEnabled(true);
            _ghostReaders?.Resume();
            _ghostReaders?.RequestRead();
            _lastStationaryGhostPollAtMs = 0;
        }

        if (matchedIndex > 0)
        {
            var existing = _callStackFrames[matchedIndex];
            var displayProj = DisplayFromProjectId(projectId) ?? existing.Project;

            if (matchedIndex < _callStackNativeLines.Count)
            {
                _callStackNativeLines[matchedIndex] = line;
            }

            _callStackFrames[matchedIndex] = existing with
            {
                Line = MapSurfaceLineIfDeferred(projectId, displayProj, moduleName, line),
                Project = displayProj
            };
        }

        surface.ShowCallStack(stopped: true, [.. _callStackFrames], activeIndex: matchedIndex, fullChain: true);
    }

    private void ClearCallStackState(bool notifySurface)
    {
        var hadFrames = _callStackFrames.Count > 0;
        _callStackFrames.Clear();
        _callStackNativeLines.Clear();
        _lastCallStackStopKey = null;

        if (notifySurface && hadFrames)
        {
            _editorSurface?.ShowCallStack(stopped: false, [], activeIndex: 0, fullChain: false);
        }
    }

    private void RefreshCallStackForModeChange()
    {
        if (!_inBreak)
        {
            return;
        }

        if (_breakStop.TrueStop is not { } stop)
        {
            _callStackFrames.Clear();
            _callStackNativeLines.Clear();
            _lastCallStackStopKey = null;
            _editorSurface?.ShowCallStack(stopped: true, [], activeIndex: 0, fullChain: false);
            return;
        }

        if (string.Equals(_settings.CallStackMode, "fullChain", StringComparison.OrdinalIgnoreCase))
        {
            _lastCallStackStopKey = stop;
            PublishFullCallStack(stop.ProjectId, stop.Module, stop.Line);
        }

        else
        {
            // When leaving fullChain while inspecting a caller frame, move VBE7's ActiveCodePane
            // back to frame 0 first and sync XLIDE's surface immediately.
            var wasViewingCaller = _breakStop.ViewingFrameIndex > 0;

            if (wasViewingCaller)
            {
                _ghostReaders?.CancelInFlight();
                _selectingCallStackFrame = true;

                try
                {
                    using (HoldCodePanes())
                    {
                        _ = CallStackReader.SelectAndShowFrame(_editor, 0, out _);
                    }
                }

                finally
                {
                    _selectingCallStackFrame = false;
                }

                ClearBreakHoverCache();
                ClearClassLocalExpansions();
                _ghostReaders?.ClearLocalsReadings();
                _ghostReaders?.SetLocalsEnabled(true);
                _ghostReaders?.Resume();
                _ghostReaders?.RequestRead();
                _lastStationaryGhostPollAtMs = 0;
            }

            _callStackFrames.Clear();
            _callStackNativeLines.Clear();
            _breakStop.NoteCallStackFrameJump(0, stop);
            _lastCallStackStopKey = stop;
            PublishCurrentCallStackFrame(stop.ProjectId, stop.Module, stop.Line, null);

            if (wasViewingCaller && _editorSurface is { } surface)
            {
                if (
                    !string.Equals(stop.Module, surface.Module, StringComparison.OrdinalIgnoreCase)
                    || !string.Equals(stop.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
                )
                {
                    ShowModuleInSurface(stop.Module, stop.ProjectId);
                }

                SyncCurrentLineForShownModule();
                var surfaceStopLine = MapSurfaceLineIfDeferred(stop.ProjectId, null, stop.Module, stop.Line);
                surface.Select(
                    stop.Module,
                    DisplayFromProjectId(stop.ProjectId),
                    surfaceStopLine,
                    1,
                    surfaceStopLine,
                    1
                );
                surface.Focus();
            }
        }
    }

    private string? ResolveUniqueDisplayForVbaProjectName(string? vbaProjectName)
    {
        if (string.IsNullOrWhiteSpace(vbaProjectName))
        {
            return null;
        }

        string? match = null;

        foreach (var (id, vbaName) in _projectVbaNames)
        {
            if (!string.Equals(vbaName, vbaProjectName, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (match is not null)
            {
                // Ambiguous (two open workbooks share the same VBProject.Name, e.g. VBAProject).
                return null;
            }

            match = DisplayFromProjectId(id);
        }

        return match;
    }

    private void PublishCurrentCallStackFrame(
        string? projectId,
        string moduleName,
        int line,
        DispatchObject? codeModule
    )
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        string? procedure = null;

        try
        {
            if (codeModule is not null)
            {
                procedure = codeModule.CallToString("ProcOfLine", line, 0);
            }

            else
            {
                using var component = FindComponent(moduleName, projectId, out _);
                using var resolvedModule = component?.GetObject("CodeModule");
                procedure = resolvedModule?.CallToString("ProcOfLine", line, 0);
            }
        }

        catch
        {
            // Fall back to module name when ProcOfLine is unavailable.
        }

        var procName = string.IsNullOrWhiteSpace(procedure) ? moduleName : procedure.Trim();
        var projectDisplay = DisplayFromProjectId(projectId);
        var raw = string.IsNullOrEmpty(projectDisplay)
            ? $"{moduleName}.{procName}"
            : $"{projectDisplay}.{moduleName}.{procName}";

        var displayLine = MapSurfaceLineIfDeferred(projectId, projectDisplay, moduleName, line);
        var frame = new SurfaceCallStackFrame(0, projectDisplay, moduleName, procName, displayLine, raw, true);

        _callStackFrames.Clear();
        _callStackNativeLines.Clear();
        _callStackFrames.Add(frame);
        _callStackNativeLines.Add(line);
        surface.ShowCallStack(stopped: true, [frame], activeIndex: 0, fullChain: false);
    }

    private void PublishFullCallStack(string? projectId, string module, int line)
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        var rawFrames = CallStackReader.ReadFrames(_editor);

        if (rawFrames is null || rawFrames.Length == 0)
        {
            // Fall back cleanly to the single stopped procedure rather than leaving stale frames.
            PublishCurrentCallStackFrame(projectId, module, line, null);
            return;
        }

        var topDisplay = DisplayFromProjectId(projectId);
        _callStackFrames.Clear();
        _callStackNativeLines.Clear();

        for (var i = 0; i < rawFrames.Length; i++)
        {
            var raw = rawFrames[i];
            var parsed = CallStackFrameParser.Parse(raw, i, null);

            if (parsed is null)
            {
                continue;
            }

            var matchesTopModule = i == 0
                && !string.IsNullOrEmpty(parsed.Module)
                && string.Equals(parsed.Module, module, StringComparison.OrdinalIgnoreCase);
            var nativeFrameLine = matchesTopModule ? line : parsed.Line;
            var isEphemeral = !string.IsNullOrEmpty(parsed.Module) && IsEphemeralComponent(parsed.Module);
            var displayProject = matchesTopModule && !string.IsNullOrEmpty(topDisplay)
                ? topDisplay
                : ResolveUniqueDisplayForVbaProjectName(parsed.Project) ?? parsed.Project;
            var frameProjectId = matchesTopModule ? projectId : ProjectIdFromDisplay(displayProject);
            var frameLine = nativeFrameLine is { } nl && !string.IsNullOrEmpty(parsed.Module)
                ? MapSurfaceLineIfDeferred(frameProjectId, displayProject, parsed.Module, nl)
                : nativeFrameLine;

            _callStackFrames.Add(
                new SurfaceCallStackFrame(
                    parsed.Index,
                    displayProject,
                    parsed.Module,
                    parsed.Procedure,
                    frameLine,
                    parsed.Raw,
                    parsed.IsNavigable && !isEphemeral
                )
            );
            _callStackNativeLines.Add(nativeFrameLine);
        }

        if (_callStackFrames.Count == 0)
        {
            PublishCurrentCallStackFrame(projectId, module, line, null);
            return;
        }

        Log.Info($"callstack: probed {_callStackFrames.Count} native frame(s) at {module}({line})");
        surface.ShowCallStack(
            stopped: true,
            [.. _callStackFrames],
            activeIndex: Math.Clamp(_breakStop.ViewingFrameIndex, 0, _callStackFrames.Count - 1),
            fullChain: true
        );
    }

    private void OnCallStackFrameSelected(int frameIndex)
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        surface.RunOnHostThread(
            () =>
            {
                if (!_inBreak || _selectingCallStackFrame)
                {
                    return;
                }

                var listIndex = _callStackFrames.FindIndex(f => f.Index == frameIndex);

                if (listIndex < 0)
                {
                    if (frameIndex >= 0 && frameIndex < _callStackFrames.Count)
                    {
                        listIndex = frameIndex;
                    }

                    else
                    {
                        return;
                    }
                }

                var chosen = _callStackFrames[listIndex];

                if (!chosen.IsNavigable)
                {
                    return;
                }

                bool jumped;
                string[]? latestFrames;
                _ghostReaders?.CancelInFlight();
                _selectingCallStackFrame = true;

                try
                {
                    using (HoldCodePanes())
                    {
                        jumped = CallStackReader.SelectAndShowFrame(_editor, chosen.Index, out latestFrames);
                    }
                }

                finally
                {
                    _selectingCallStackFrame = false;
                }

                if (jumped)
                {
                    ClearBreakHoverCache();
                    ClearClassLocalExpansions();
                    _ghostReaders?.ClearLocalsReadings();
                    _ghostReaders?.SetLocalsEnabled(true);
                    _ghostReaders?.Resume();
                    _ghostReaders?.RequestRead();
                    _lastStationaryGhostPollAtMs = 0;
                }

                if (!jumped)
                {
                    if (latestFrames is { Length: > 0 } && _breakStop.TrueStop is { } currentStop)
                    {
                        var topDisplay = DisplayFromProjectId(currentStop.ProjectId);
                        _callStackFrames.Clear();
                        _callStackNativeLines.Clear();

                        for (var i = 0; i < latestFrames.Length; i++)
                        {
                            var parsed = CallStackFrameParser.Parse(latestFrames[i], i, null);

                            if (parsed is null)
                            {
                                continue;
                            }

                            var matchesTop = i == 0
                                && string.Equals(parsed.Module, currentStop.Module, StringComparison.OrdinalIgnoreCase);
                            var isEphemeral = !string.IsNullOrEmpty(parsed.Module)
                                && IsEphemeralComponent(parsed.Module);
                            var displayProj = matchesTop && !string.IsNullOrEmpty(topDisplay)
                                ? topDisplay
                                : ResolveUniqueDisplayForVbaProjectName(parsed.Project) ?? parsed.Project;

                            var nativeFallbackLine = matchesTop ? currentStop.Line : parsed.Line;
                            var fallbackProjectId = matchesTop
                                ? currentStop.ProjectId
                                : ProjectIdFromDisplay(displayProj);
                            var fallbackLine = nativeFallbackLine is { } nfl && !string.IsNullOrEmpty(parsed.Module)
                                ? MapSurfaceLineIfDeferred(fallbackProjectId, displayProj, parsed.Module, nfl)
                                : nativeFallbackLine;

                            _callStackFrames.Add(
                                new SurfaceCallStackFrame(
                                    parsed.Index,
                                    displayProj,
                                    parsed.Module,
                                    parsed.Procedure,
                                    fallbackLine,
                                    parsed.Raw,
                                    parsed.IsNavigable && !isEphemeral
                                )
                            );
                            _callStackNativeLines.Add(nativeFallbackLine);
                        }

                        if (_callStackFrames.Count > 0)
                        {
                            surface.ShowCallStack(
                                stopped: true,
                                [.. _callStackFrames],
                                activeIndex: Math.Clamp(_breakStop.ViewingFrameIndex, 0, _callStackFrames.Count - 1),
                                fullChain: true
                            );
                        }
                    }

                    return;
                }

                try
                {
                    using var pane = _editor.GetObject("ActiveCodePane");

                    if (pane is null)
                    {
                        return;
                    }

                    Span<int> selection = stackalloc int[4];
                    pane.InvokeInt32s("GetSelection", selection);
                    var targetLine = Math.Max(1, selection[0]);

                    using var codeModule = pane.GetObject("CodeModule");
                    using var component = codeModule?.GetObject("Parent");
                    var targetModule = component?.GetString("Name");

                    if (string.IsNullOrEmpty(targetModule))
                    {
                        return;
                    }

                    var (charCol, _) = FromVbeByteSelection(
                        codeModule,
                        targetLine,
                        selection[1],
                        targetLine,
                        selection[1]
                    );
                    var targetCol = Math.Max(1, charCol);

                    string? targetProject = null;

                    try
                    {
                        using var collection = component?.GetObject("Collection");
                        using var owner = collection?.GetObject("Parent");
                        targetProject = owner is null ? null : ProjectReader.Identity(owner).Id;
                    }

                    catch
                    {
                        // Keep targetProject null when project identity is unavailable.
                    }

                    var targetDisplay = DisplayFromProjectId(targetProject);
                    var surfaceTargetLine = MapSurfaceLineIfDeferred(
                        targetProject,
                        targetDisplay,
                        targetModule,
                        targetLine
                    );
                    var matchesChosenModule = string.IsNullOrEmpty(chosen.Module)
                        || string.Equals(chosen.Module, targetModule, StringComparison.OrdinalIgnoreCase);

                    if (matchesChosenModule)
                    {
                        _breakStop.NoteCallStackFrameJump(
                            listIndex,
                            new BreakLocation(targetProject, targetModule, targetLine)
                        );

                        if (listIndex < _callStackNativeLines.Count)
                        {
                            _callStackNativeLines[listIndex] = targetLine;
                        }

                        _callStackFrames[listIndex] = chosen with
                        {
                            Line = surfaceTargetLine,
                            Project = targetDisplay ?? chosen.Project
                        };
                    }

                    else
                    {
                        _breakStop.NoteSurfaceNavigation(new BreakLocation(targetProject, targetModule, targetLine));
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

                    var switchedModule = !string.Equals(
                        targetModule,
                        surface.Module,
                        StringComparison.OrdinalIgnoreCase
                    )
                        || !string.Equals(targetProject, _shownProject, StringComparison.OrdinalIgnoreCase);

                    if (switchedModule)
                    {
                        ShowModuleInSurface(targetModule, targetProject);
                    }

                    if (switchedModule || leavingNonCodeTab)
                    {
                        PublishModules();
                    }

                    surface.Select(
                        targetModule,
                        targetDisplay,
                        surfaceTargetLine,
                        targetCol,
                        surfaceTargetLine,
                        targetCol
                    );
                    SyncCurrentLineForShownModule();

                    surface.ShowCallStack(
                        stopped: true,
                        [.. _callStackFrames],
                        activeIndex: matchesChosenModule
                            ? listIndex
                            : Math.Clamp(_breakStop.ViewingFrameIndex, 0, _callStackFrames.Count - 1),
                        fullChain: true
                    );
                    surface.Focus();
                    Log.Info($"callstack: jumped to frame #{chosen.Index} -> {targetModule}({targetLine})");
                }

                catch (Exception ex)
                {
                    Log.Verbose($"callstack: frame #{chosen.Index} jump failed ({ex.GetType().Name})");
                }
            }
        );
    }
}
