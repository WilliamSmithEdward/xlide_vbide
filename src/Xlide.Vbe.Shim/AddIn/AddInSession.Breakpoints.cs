using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;

namespace Xlide.Vbe.Shim.AddIn;

internal sealed partial class AddInSession
{
    /// <summary>
    /// Brings a module's breakpoints - the editor's and the record the margin draws from - to
    /// where they belong after a write.
    ///
    /// The record used to follow the TEXT, shifting with every edit that added or removed lines.
    /// The editor's own breakpoints follow the WRITE: lines below a window move with it, and a
    /// line the write touched loses its breakpoint, whether it was deleted or replaced in place.
    /// A replaced line still exists, so its breakpoint is put back; a deleted line's is gone.
    /// Issue #84 is the gap between the record and the editor: a deleted statement left its dot
    /// on the next line, a run did not stop, and F9 on the dot asked the editor to toggle a
    /// breakpoint it did not have, which SET one that nothing drew.
    /// </summary>
    private void ReconcileBreakpointsAfterWrite(
        string component,
        string? projectDisplay,
        string? projectId,
        List<Core.Editor.Breakpoints.WrittenWindow> windows,
        string text
    )
    {
        if (windows.Count == 0)
        {
            return;
        }

        var key = WrittenKey(component, projectDisplay);

        if (!_breakpoints.TryGetValue(key, out var record) || record.Lines.Count == 0)
        {
            return;
        }

        var lines = text
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Split('\n');
        var ownerProject = projectId ?? ProjectIdFromDisplay(projectDisplay) ?? _shownProject;
        var shown = !_deferBreakpointRestoresDuringFlush
            && string.Equals(component, _editorSurface?.Module, StringComparison.OrdinalIgnoreCase)
            && string.Equals(projectDisplay, DisplayFromProjectId(_shownProject), StringComparison.OrdinalIgnoreCase);

        // Lines still waiting in the pending or deferred restore queues have NOT been armed in the
        // VBE yet, so LeftByEditor must not treat them as held by the editor.
        var unarmed = new HashSet<int>();

        foreach (var entry in _pendingBreakpointRestores)
        {
            if (
                string.Equals(entry.Component, component, StringComparison.OrdinalIgnoreCase)
                && string.Equals(entry.ProjectId, ownerProject, StringComparison.OrdinalIgnoreCase)
            )
            {
                unarmed.Add(entry.Line);
            }
        }

        foreach (var entry in _deferredBreakpointRestores)
        {
            if (
                string.Equals(entry.Component, component, StringComparison.OrdinalIgnoreCase)
                && string.Equals(entry.ProjectId, ownerProject, StringComparison.OrdinalIgnoreCase)
            )
            {
                unarmed.Add(entry.Line);
            }
        }

        var wanted = Core.Editor.Breakpoints.AfterWrite(record.Lines, windows, lines);
        var armedBefore = unarmed.Count == 0
            ? (IEnumerable<int>)record.Lines
            : record.Lines.Where(line => !unarmed.Contains(line));
        var held = Core.Editor.Breakpoints.LeftByEditor(armedBefore, windows);

        // THE EDITOR FORGOT EVERY BREAKPOINT ON A LINE THE WRITE TOUCHED, replaced in place or
        // not: measured through ReplaceLine from the Immediate window on 2026-10-08, and the run
        // went straight past it. The ones worth keeping - a statement the developer typed on -
        // are put back through the editor's own toggle, the one way there is to set one.
        // Drop stale queued restores for this module before scheduling the fresh set.
        if (_pendingBreakpointRestores.Count > 0)
        {
            var keep = _pendingBreakpointRestores
                .Where(
                    entry =>
                        !(string.Equals(entry.Component, component, StringComparison.OrdinalIgnoreCase)
                            && string.Equals(entry.ProjectId, ownerProject, StringComparison.OrdinalIgnoreCase))
                )
                .ToList();
            _pendingBreakpointRestores.Clear();

            foreach (var entry in keep)
            {
                _pendingBreakpointRestores.Enqueue(entry);
            }
        }

        _deferredBreakpointRestores.RemoveAll(
            entry => string.Equals(entry.Component, component, StringComparison.OrdinalIgnoreCase)
                && string.Equals(entry.ProjectId, ownerProject, StringComparison.OrdinalIgnoreCase)
        );

        // ToggleBreakpoint is posted asynchronously by the VBE, so restoring multiple breakpoints
        // synchronously in one loop overwrites the pane selection before the first toggle lands.
        // Restore the first immediately when no toggle is already in flight on this tick, and queue
        // any remaining lines one per poll tick, restoring the saved selection only once the queue drains.
        var missing = wanted
            .Where(line => !held.Contains(line))
            .OrderBy(line => line)
            .ToList();

        if (!shown)
        {
            foreach (var line in missing)
            {
                _deferredBreakpointRestores.Add((component, ownerProject, line));
            }
        }

        else if (missing.Count > 0)
        {
            var startIndex = 0;

            if (!_breakpointTogglePostedThisTick && _pendingBreakpointRestores.Count == 0)
            {
                if (!RestoreBreakpoint(component, missing[0]))
                {
                    wanted.Remove(missing[0]);
                }

                startIndex = 1;
            }

            for (var index = startIndex; index < missing.Count; index++)
            {
                _pendingBreakpointRestores.Enqueue((component, _shownProject, missing[index]));
            }

            if (
                _pendingBreakpointRestores.Count > 0
                || _selectionToPutBack is not null || _breakpointTogglePostedThisTick
            )
            {
                UpdatePolling();
            }
        }

        if (wanted.SetEquals(record.Lines))
        {
            return;
        }

        Log.Info(
            $"breakpoint: {component} written, [{string.Join(",", record.Lines)}] -> [{string.Join(",", wanted)}]"
        );
        _breakpoints[key] = record with { Lines = wanted };

        if (shown)
        {
            PublishBreakpoints();
        }
    }

    /// <summary>
    /// Additional breakpoints awaiting restoration after a multi-breakpoint write, pumped one per
    /// message-pump tick so each posted ToggleBreakpoint lands on its own line.
    /// </summary>
    private readonly Queue<(string Component, string? ProjectId, int Line)> _pendingBreakpointRestores = new();

    /// <summary>
    /// Breakpoints for modules that were switched away from before their restore queue drained,
    /// re-enqueued as soon as the module becomes shown again.
    /// </summary>
    private readonly List<(string Component, string? ProjectId, int Line)> _deferredBreakpointRestores = [];

    /// <summary>
    /// User gutter/F9 toggles deferred by one pump tick when FlushEdits() just posted a
    /// breakpoint restore on the same tick, preventing two async toggles from landing on one line.
    /// </summary>
    private readonly Queue<(string Component, string? ProjectId, int Line)> _pendingUserBreakpointToggles = new();
    private bool _deferBreakpointRestoresDuringFlush;
    private bool _breakpointTogglePostedThisTick;
    private readonly Queue<(int Command, bool SkipDesignerApply)> _deferredDebugCommands = new();
    private bool _executingDeferredDebugCommand;
    private (string Component, string? ProjectId, int Line, int Column)? _returnAfterDeferredRestore;

    /// <summary>
    /// Dispatches at most one queued breakpoint restore or deferred user toggle. Returns true when
    /// a toggle or pane switch was initiated on this tick so PutBackMovedSelection and deferred
    /// debug commands wait until the following tick.
    /// </summary>
    private bool PumpPendingBreakpointRestore()
    {
        var hadWork = false;

        while (_pendingBreakpointRestores.Count > 0)
        {
            hadWork = true;
            var next = _pendingBreakpointRestores.Dequeue();
            var stillShown = string.Equals(_editorSurface?.Module, next.Component, StringComparison.OrdinalIgnoreCase)
                && string.Equals(_shownProject, next.ProjectId, StringComparison.OrdinalIgnoreCase);

            if (!stillShown)
            {
                if (
                    !_deferredBreakpointRestores.Any(
                        entry => string.Equals(entry.Component, next.Component, StringComparison.OrdinalIgnoreCase)
                            && string.Equals(entry.ProjectId, next.ProjectId, StringComparison.OrdinalIgnoreCase)
                            && entry.Line == next.Line
                    )
                )
                {
                    _deferredBreakpointRestores.Add(next);
                }

                continue;
            }

            if (!RestoreBreakpoint(next.Component, next.Line))
            {
                var display = DisplayFromProjectId(next.ProjectId);
                var key = WrittenKey(next.Component, display);

                if (_breakpoints.TryGetValue(key, out var rec) && rec.Lines.Contains(next.Line))
                {
                    var updated = new SortedSet<int>(rec.Lines);
                    updated.Remove(next.Line);
                    _breakpoints[key] = rec with { Lines = updated };
                    PublishBreakpoints();
                }

                continue;
            }

            if (
                _pendingBreakpointRestores.Count == 0
                && _pendingUserBreakpointToggles.Count == 0
                && _selectionToPutBack is null && !_breakpointTogglePostedThisTick
            )
            {
                UpdatePolling();
            }

            return true;
        }

        while (_pendingUserBreakpointToggles.Count > 0)
        {
            hadWork = true;
            var toggle = _pendingUserBreakpointToggles.Dequeue();
            var stillShown = string.Equals(_editorSurface?.Module, toggle.Component, StringComparison.OrdinalIgnoreCase)
                && string.Equals(_shownProject, toggle.ProjectId, StringComparison.OrdinalIgnoreCase);

            if (!stillShown)
            {
                if (ShowModule(toggle.Component, DisplayFromProjectId(toggle.ProjectId)) is not null)
                {
                    continue;
                }
            }

            if (ApplyUserToggleBreakpointNow(toggle.Component, toggle.Line))
            {
                return true;
            }
        }

        if (_deferredDebugCommands.Count > 0 && _deferredBreakpointRestores.Count > 0)
        {
            if (_returnAfterDeferredRestore is null && _editorSurface?.Module is { } activeModule)
            {
                _returnAfterDeferredRestore = (
                    activeModule,
                    _shownProject,
                    _editorSurface.CaretLine,
                    _editorSurface.CaretColumn
                );
            }

            while (_deferredBreakpointRestores.Count > 0)
            {
                hadWork = true;
                var next = _deferredBreakpointRestores[0];
                var display = DisplayFromProjectId(next.ProjectId);

                if (ShowModule(next.Component, display) is null && _pendingBreakpointRestores.Count > 0)
                {
                    UpdatePolling();
                    return true;
                }

                // Module is no longer open or had no pane to restore into; drop its stale deferred entries.
                _deferredBreakpointRestores.RemoveAll(
                    entry => string.Equals(entry.Component, next.Component, StringComparison.OrdinalIgnoreCase)
                        && string.Equals(entry.ProjectId, next.ProjectId, StringComparison.OrdinalIgnoreCase)
                );
            }
        }

        if (hadWork)
        {
            UpdatePolling();
        }

        return false;
    }

    /// <summary>
    /// The pane selection a breakpoint restore moved, to put back on the next poll. Not put back
    /// at once: the toggle is POSTED by the editor and runs after this code returns, so a
    /// selection restored on the spot is the one the toggle lands on - the breakpoint came back
    /// one line down, on the line the caret had been (the first live run, 2026-10-08). While
    /// stopped, that selection is what the poll reads as the current statement, so it goes back
    /// as soon as the toggle has run.
    /// </summary>
    private (string Component, int StartLine, int StartColumn, int EndLine, int EndColumn)? _selectionToPutBack;

    /// <summary>Sets again a breakpoint the editor forgot, through its own toggle.</summary>
    private bool RestoreBreakpoint(string component, int line)
    {
        try
        {
            using var pane = FindCodePane(component, _shownProject);

            if (pane is null)
            {
                return false;
            }

            // Only while stopped. In design mode the native caret is copied from the page
            // before every command, so where the toggle leaves it does not matter.
            Span<int> was = stackalloc int[4];
            pane.InvokeInt32s("GetSelection", was);

            if (_inBreak && was[0] >= 1 && _selectionToPutBack is null)
            {
                _selectionToPutBack = (component, was[0], was[1], was[2], was[3]);
            }

            pane.Invoke("SetSelection", line, 1, line, 1);
            RecordHostCaretBaselineFromActivePane();
            var ran = VbeCommands.Execute(_editor, VbeCommands.Command.ToggleBreakpoint).Ran;

            if (ran)
            {
                _breakpointTogglePostedThisTick = true;
            }

            Log.Info(
                $"breakpoint: {component}({line}) put back after the write{(ran ? string.Empty : " - the editor refused")}"
            );
            return ran;
        }

        catch (Exception ex)
        {
            Log.Error($"breakpoint: {component}({line}) could not be put back after the write", ex);
            return false;
        }
    }

    /// <summary>Puts back the selection a breakpoint restore moved, once the posted toggle has run.</summary>
    private void PutBackMovedSelection()
    {
        if (_selectionToPutBack is not { } moved)
        {
            return;
        }

        _selectionToPutBack = null;
        UpdatePolling();

        try
        {
            using var pane = FindCodePane(moved.Component, _shownProject);
            pane?.Invoke("SetSelection", moved.StartLine, moved.StartColumn, moved.EndLine, moved.EndColumn);
            RecordHostCaretBaselineFromActivePane();
        }

        catch (Exception)
        {
            // The selection was on a line the write took away; the toggle's line stands.
        }
    }

    private enum BreakpointToggleOutcome
    {
        Applied,
        Queued,
        Rejected
    }

    /// <summary>Toggles a breakpoint on a line of the module currently shown.</summary>
    private void ToggleBreakpoint(int line) => _ = ToggleBreakpointOutcome(line);

    private BreakpointToggleOutcome ToggleBreakpointOutcome(int line)
    {
        var module = _editorSurface?.Module;

        if (module is null || line < 1)
        {
            return BreakpointToggleOutcome.Rejected;
        }

        // THE EDITS FIRST, so the record below is reconciled with what the editor holds: a line
        // deleted under a dot has taken the editor's breakpoint with it by the time this reads
        // the record, and the lines are numbered as the editor numbers them.
        // In Break Mode, silently apply Edit-and-Continue edits for this module so breakpoints
        // land on the exact shifted line; if a structural edit requires Reset, refuse cleanly
        // without popping a modal while editing (#607).
        if (
            (_inBreak || EffectiveProjectMode() == BreakMode) && _editorSurface?.HasUnwritten(
                module,
                _editorSurface.Project
            )
            == true
        )
        {
            if (!TryCommitDeferredBreakEditsForModule(module, _editorSurface.Project))
            {
                _editorSurface.Notify(
                    "Code changes have not reached VBA. Reset to apply them before running, stepping, compiling or saving."
                );
                return BreakpointToggleOutcome.Rejected;
            }
        }

        else
        {
            _editorSurface?.FlushEdits();
        }

        // Clearing is never validity-gated. A recorded dot must always answer a click,
        // whatever its line has since become: gating the clear on the line still being
        // executable left a drifted dot that five clicks could not remove (2026-08-04).
        var key = BreakpointKey(module);
        var clearing = _breakpoints.TryGetValue(key, out var recorded) && recorded.Lines.Contains(line);

        // THE WHOLE MODULE, not the one line. Whether a line can carry a breakpoint depends on
        // whether it sits inside a Type or an Enum, which the line itself cannot say - see
        // Core.Editor.Breakpoints, and the margin dots on Enum members that came of asking it
        // one line at a time.
        var carries = Core.Editor.Breakpoints.CanCarry(SurfaceLines(), line);

        // A RECORDED DOT ON A LINE THAT CANNOT CARRY ONE is a record the editor has already
        // left: it holds no breakpoint there, so asking it to toggle one would SET one, or put
        // "Breakpoint not allowed on this line" on screen for a blank. The record is corrected
        // and the editor is not asked (#84).
        if (clearing && !carries)
        {
            recorded!.Lines.Remove(line);
            _editorSurface?.ShowBreakpoints([.. recorded.Lines]);
            Log.Info($"breakpoint: {module}({line}) is no longer a statement; the stale record was dropped");
            return BreakpointToggleOutcome.Applied;
        }

        if (!clearing && !carries)
        {
            // Refused silently on screen, by design (the developer, 2026-08-04): the hover
            // preview already showed an orange cross where no breakpoint can go, and a click
            // there draws nothing - nothing may ever appear that looks like a breakpoint the
            // developer did not get. The page mirrors Core.Editor.Breakpoints for that preview.
            Log.Info($"breakpoint: {module}({line}) is not an executable statement");
            return BreakpointToggleOutcome.Rejected;
        }

        if (
            clearing
            && (_pendingBreakpointRestores.Any(
                entry => string.Equals(entry.Component, module, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(entry.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
                    && entry.Line == line
            )
                || _deferredBreakpointRestores.Any(
                    entry => string.Equals(entry.Component, module, StringComparison.OrdinalIgnoreCase)
                        && string.Equals(entry.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
                        && entry.Line == line
                ))
        )
        {
            // The native breakpoint was not re-armed yet; cancelling the queued restore clears it cleanly.
            var remaining = _pendingBreakpointRestores
                .Where(
                    entry =>
                        !(string.Equals(entry.Component, module, StringComparison.OrdinalIgnoreCase)
                            && string.Equals(entry.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
                            && entry.Line == line)
                )
                .ToList();
            _pendingBreakpointRestores.Clear();

            foreach (var entry in remaining)
            {
                _pendingBreakpointRestores.Enqueue(entry);
            }

            _deferredBreakpointRestores.RemoveAll(
                entry => string.Equals(entry.Component, module, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(entry.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
                    && entry.Line == line
            );

            recorded!.Lines.Remove(line);
            _editorSurface?.ShowBreakpoints([.. recorded.Lines]);
            Log.Info($"breakpoint: {module}({line}) cleared from pending restore queue");
            return BreakpointToggleOutcome.Applied;
        }

        if (
            _breakpointTogglePostedThisTick
            || _pendingBreakpointRestores.Count > 0
            || _pendingUserBreakpointToggles.Count > 0
        )
        {
            // FlushEdits() just posted a ToggleBreakpoint on this tick; queue the user's toggle
            // for the next tick so SetSelection does not redirect the earlier posted toggle.
            _pendingUserBreakpointToggles.Enqueue((module, _shownProject, line));
            UpdatePolling();
            return BreakpointToggleOutcome.Queued;
        }

        return ApplyUserToggleBreakpointNow(module, line)
            ? BreakpointToggleOutcome.Applied
            : BreakpointToggleOutcome.Rejected;
    }

    private bool ApplyUserToggleBreakpointNow(string module, int line)
    {
        var key = BreakpointKey(module);

        try
        {
            // The command acts on the caret, so the caret is put on the line first. Everything the
            // developer typed went in above: a breakpoint is set by line number, and writing the
            // module afterwards would move it.

            // The SHOWN project's copy, not the first module of that name. Without it the
            // command lands in whichever workbook answered first, which is how a breakpoint got
            // set on the twin.
            using var pane = FindCodePane(module, _shownProject);

            if (pane is null)
            {
                return false;
            }

            // While stopped in break mode, ActiveCodePane.GetSelection is how UpdateDebugState
            // tracks the current statement line. Save the prior selection so PutBackMovedSelection
            // restores it after the async toggle lands rather than shifting the yellow marker.
            if (_inBreak && _selectionToPutBack is null)
            {
                Span<int> was = stackalloc int[4];
                pane.InvokeInt32s("GetSelection", was);

                if (was[0] >= 1)
                {
                    _selectionToPutBack = (module, was[0], was[1], was[2], was[3]);
                }
            }

            pane.Invoke("SetSelection", line, 1, line, 1);
            RecordHostCaretBaselineFromActivePane();

            if (!VbeCommands.Execute(_editor, VbeCommands.Command.ToggleBreakpoint).Ran)
            {
                return false;
            }

            _breakpointTogglePostedThisTick = true;
            UpdatePolling();

            if (!_breakpoints.TryGetValue(key, out var held))
            {
                held = new BreakpointRecord(module, DisplayFromProjectId(_shownProject), []);
                _breakpoints[key] = held;
            }

            var lines = held.Lines;

            if (!lines.Remove(line))
            {
                lines.Add(line);
            }

            _editorSurface?.ShowBreakpoints([.. lines]);
            Log.Info($"breakpoint: {module}({line}) {(lines.Contains(line) ? "set" : "cleared")}");
            return true;
        }

        catch (Exception ex)
        {
            Log.Error($"breakpoint: {module}({line}) could not be toggled", ex);
            return false;
        }
    }

    /// <summary>Sends the surface the breakpoints belonging to the module it is showing.</summary>
    private void PublishBreakpoints()
    {
        var module = _editorSurface?.Module;

        if (module is null)
        {
            return;
        }

        _editorSurface?.ShowBreakpoints([.. BreakpointsFor(module)]);
    }
}
