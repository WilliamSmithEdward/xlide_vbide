namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// A module and 1-based line inside an optional workbook project identity.
/// </summary>
public readonly record struct BreakLocation(string? ProjectId, string Module, int Line)
{
    /// <summary>Whether two locations name the same project, module, and line.</summary>
    public bool Matches(BreakLocation? other) =>
        other is { } target
            && Line == target.Line
            && string.Equals(Module, target.Module, StringComparison.OrdinalIgnoreCase)
            && string.Equals(ProjectId, target.ProjectId, StringComparison.OrdinalIgnoreCase);

    /// <summary>Whether this location sits inside the given project and module.</summary>
    public bool MatchesModule(string? projectId, string? module) =>
        !string.IsNullOrEmpty(module)
            && string.Equals(Module, module, StringComparison.OrdinalIgnoreCase)
            && (ProjectId is null
                || projectId is null
                || string.Equals(ProjectId, projectId, StringComparison.OrdinalIgnoreCase));
}

/// <summary>
/// Decision emitted by <see cref="BreakStopTracker.OnBreakPoll"/> for one debug-poll tick in Break Mode.
/// </summary>
public readonly record struct BreakPollDecision(
    bool StopChanged,
    bool PaneNavigationChanged,
    bool ShouldFollowCaret,
    bool ShouldRepublishCallStack,
    bool IsNonExecutionJump,
    bool ReturnedToTrueStop
);

/// <summary>
/// Tracks the authoritative Break Mode execution stop separately from VBE7's mutable
/// <c>ActiveCodePane</c> selection (#573).
///
/// VBE7's extensibility object model exposes only <c>ActiveCodePane.GetSelection()</c>, not the
/// debugger's instruction pointer directly. In Break Mode, VBE7's selection moves both when
/// execution advances (entering Break Mode, Step Into/Over/Out, Run, Run to Cursor, Set Next
/// Statement) and when the developer merely inspects another location without moving execution
/// (clicking Show in VBE7's native Call Stack dialog, clicking a frame in XLIDE's Call Stack
/// pane, navigating with Go to Definition/Explorer/Search, or switching tabs).
///
/// Keeping <see cref="TrueStop"/> separate from <see cref="LastObservedPane"/> ensures the yellow
/// current-statement marker and frame 0 of the Call Stack pane only move when execution actually
/// moves, while the surface and caret still follow native Call Stack Show jumps cleanly.
/// </summary>
public sealed class BreakStopTracker
{
    /// <summary>
    /// Settle window when a step was posted from <see cref="TrueStop"/> itself (covers stepping
    /// between statements on the same line, such as colon-separated loops, while staying well
    /// above the 150ms debug poll interval so a slightly slow step never expires prematurely).
    /// </summary>
    public const long SameLocationStepTimeoutMs = 400;

    /// <summary>
    /// Settle window when a step was posted while inspecting a caller or another navigated line.
    /// Any real step jumps VBE7 back to the executing procedure, so a timeout without moving off
    /// the inspected line leaves <see cref="TrueStop"/> untouched rather than corrupting it.
    /// </summary>
    public const long InspectedLocationStepTimeoutMs = 1000;

    /// <summary>
    /// Grace window for ignoring a spurious <c>RunMode</c> reading while paused in Break Mode
    /// with no execution step in flight. VBE7 transiently reports <c>vbext_vm_Run</c> (~10-20ms)
    /// while closing its native Call Stack dialog and activating a caller pane in another module
    /// (#573); debouncing avoids wiping <see cref="TrueStop"/> and flickering the UI.
    /// </summary>
    public const long TransientRunDebounceMs = 150;

    /// <summary>Whether the host is currently paused in Break Mode.</summary>
    public bool InBreak { get; private set; }

    /// <summary>Where VBA execution is actually paused (the yellow arrow's true owner).</summary>
    public BreakLocation? TrueStop { get; private set; }

    /// <summary>The procedure name at <see cref="TrueStop"/>, when known.</summary>
    public string? TrueStopProcedure { get; private set; }

    /// <summary>The latest <c>ActiveCodePane</c> location observed during Break Mode.</summary>
    public BreakLocation? LastObservedPane { get; private set; }

    /// <summary>The currently highlighted Call Stack frame index (0 = executing frame).</summary>
    public int ViewingFrameIndex { get; private set; }

    /// <summary>Whether an execution-moving debug command is currently in flight.</summary>
    public bool PendingStep { get; private set; }

    /// <summary>True when the in-flight step is <c>SetNextStatement</c>.</summary>
    public bool PendingStepIsSetNextStatement { get; private set; }

    /// <summary>True when the in-flight step is <c>RunToCursor</c>.</summary>
    public bool PendingStepIsRunToCursor { get; private set; }

    private long _pendingStepArmedAtMs;
    private BreakLocation? _preStepObservedPane;
    private long? _transientRunStartedAtMs;
    private bool _reacquireStopOnNextPoll;

    /// <summary>Clears all break-mode tracking when execution leaves Break Mode.</summary>
    public void OnLeaveBreak()
    {
        InBreak = false;
        TrueStop = null;
        TrueStopProcedure = null;
        LastObservedPane = null;
        ViewingFrameIndex = 0;
        PendingStep = false;
        PendingStepIsSetNextStatement = false;
        PendingStepIsRunToCursor = false;
        _pendingStepArmedAtMs = 0;
        _preStepObservedPane = null;
        _transientRunStartedAtMs = null;
        _reacquireStopOnNextPoll = false;
    }

    /// <summary>
    /// Adjusts <see cref="TrueStop"/> (and <see cref="LastObservedPane"/> if matching) after
    /// break-mode Edit-and-Continue lines shift the stopped line inside VBE7 (#607).
    /// </summary>
    public void AdjustTrueStopLine(string? projectId, string module, int newLine)
    {
        if (newLine < 1 || TrueStop is not { } current || !current.MatchesModule(projectId, module))
        {
            return;
        }

        if (current.Line == newLine)
        {
            return;
        }

        var shifted = current with { Line = newLine };
        TrueStop = shifted;

        if (LastObservedPane is { } observed && observed.Matches(current))
        {
            LastObservedPane = shifted;
        }
    }

    /// <summary>
    /// Decides whether a <c>RunMode</c> reading while <see cref="InBreak"/> is true represents a
    /// real resume (leaving Break Mode) or VBE7's brief transient <c>RunMode</c> blip while
    /// activating a cross-module caller pane from the native Call Stack dialog (#573).
    /// </summary>
    public bool ShouldLeaveBreakOnRunMode(long nowMs, bool inNativeVbeMode = false)
    {
        if (!InBreak || PendingStep || inNativeVbeMode)
        {
            _transientRunStartedAtMs = null;
            return true;
        }

        if (_transientRunStartedAtMs is not { } startedAt)
        {
            _transientRunStartedAtMs = nowMs;
            return false;
        }

        if (nowMs - startedAt < TransientRunDebounceMs)
        {
            return false;
        }

        _transientRunStartedAtMs = null;
        return true;
    }

    /// <summary>Records the procedure name for <see cref="TrueStop"/> once resolved by the host.</summary>
    public void SetTrueStopProcedure(string? procedureName) =>
        TrueStopProcedure = string.IsNullOrWhiteSpace(procedureName) ? null : procedureName.Trim();

    /// <summary>
    /// Arms pending-step tracking for an execution-moving command (Run, Step Into/Over/Out,
    /// Run to Cursor, or Set Next Statement). Pass <paramref name="preStepObservedPane"/> captured
    /// before any <c>SyncCaretToPane</c> call so Set Next Statement baselines cleanly.
    /// </summary>
    public void NoteExecutionStep(
        long nowMs,
        bool isSetNextStatement = false,
        BreakLocation? preStepObservedPane = null,
        bool isRunToCursor = false
    )
    {
        PendingStep = true;
        PendingStepIsSetNextStatement = isSetNextStatement;
        PendingStepIsRunToCursor = isRunToCursor;
        _pendingStepArmedAtMs = nowMs;
        _preStepObservedPane = preStepObservedPane ?? LastObservedPane ?? TrueStop;
    }

    /// <summary>
    /// Records an explicit caller-frame jump initiated from XLIDE's docked Call Stack pane without
    /// altering <see cref="TrueStop"/>.
    /// </summary>
    public void NoteCallStackFrameJump(int frameIndex, BreakLocation target)
    {
        ViewingFrameIndex = Math.Max(0, frameIndex);
        LastObservedPane = target;
    }

    /// <summary>
    /// Updates <see cref="ViewingFrameIndex"/> after matching a native Call Stack Show target.
    /// </summary>
    public void SetViewingFrameIndex(int frameIndex) => ViewingFrameIndex = Math.Max(0, frameIndex);

    /// <summary>
    /// Records a non-execution navigation initiated by XLIDE (GoTo, Explorer click, or tab switch)
    /// while paused in Break Mode so subsequent polls do not mistake it for a new stop or fight
    /// the caret.
    /// </summary>
    public void NoteSurfaceNavigation(BreakLocation target)
    {
        if (!InBreak)
        {
            return;
        }

        LastObservedPane = target;

        if (TrueStop is { } stop && target.Matches(stop))
        {
            ViewingFrameIndex = 0;
        }
    }

    /// <summary>
    /// Marks that the developer left Native VBE Mode while paused in Break Mode, so the next poll
    /// refreshes <see cref="TrueStop"/> in case they stepped or dragged the native arrow directly.
    /// </summary>
    public void NoteReturnedFromNativeVbe()
    {
        if (InBreak)
        {
            _reacquireStopOnNextPoll = true;
        }
    }

    /// <summary>
    /// Computes which line (if any) should carry the yellow current-statement marker on the
    /// currently displayed module.
    /// </summary>
    public int? CurrentLineForShownModule(string? shownProjectId, string? shownModule, bool markerCarries)
    {
        if (!InBreak || !markerCarries || TrueStop is not { } stop)
        {
            return null;
        }

        return stop.MatchesModule(shownProjectId, shownModule) ? stop.Line : null;
    }

    /// <summary>
    /// Processes one Break Mode poll observation of VBE7's <c>ActiveCodePane</c> selection.
    /// </summary>
    public BreakPollDecision OnBreakPoll(
        BreakLocation? observedPane,
        long nowMs,
        bool inNativeVbeMode = false,
        string? observedProcedure = null,
        bool observedLineCanCarryStatement = true
    )
    {
        _transientRunStartedAtMs = null;

        if (inNativeVbeMode)
        {
            if (!InBreak)
            {
                InBreak = true;
                TrueStop = observedPane;
                SetTrueStopProcedure(observedProcedure);
            }

            LastObservedPane = observedPane;
            _reacquireStopOnNextPoll = true;
            return new BreakPollDecision(
                StopChanged: false,
                PaneNavigationChanged: false,
                ShouldFollowCaret: false,
                ShouldRepublishCallStack: false,
                IsNonExecutionJump: false,
                ReturnedToTrueStop: false
            );
        }

        // Entering Break Mode or returning from Native VBE Mode establishes the authoritative stop.
        if (!InBreak || _reacquireStopOnNextPoll)
        {
            InBreak = true;
            _reacquireStopOnNextPoll = false;
            PendingStep = false;
            PendingStepIsSetNextStatement = false;
            _preStepObservedPane = null;
            TrueStop = observedPane;
            SetTrueStopProcedure(observedProcedure);
            LastObservedPane = observedPane;
            ViewingFrameIndex = 0;

            return new BreakPollDecision(
                StopChanged: true,
                PaneNavigationChanged: true,
                ShouldFollowCaret: true,
                ShouldRepublishCallStack: true,
                IsNonExecutionJump: false,
                ReturnedToTrueStop: false
            );
        }

        // An execution-moving command is in flight: wait for VBE7's pane to land on the new stop.
        if (PendingStep)
        {
            if (PendingStepIsSetNextStatement)
            {
                return EvaluatePendingSetNextStatement(
                    observedPane,
                    nowMs,
                    observedProcedure,
                    observedLineCanCarryStatement
                );
            }

            if (PendingStepIsRunToCursor)
            {
                return EvaluatePendingRunToCursor(
                    observedPane,
                    nowMs,
                    observedProcedure,
                    observedLineCanCarryStatement
                );
            }

            return EvaluatePendingStep(observedPane, nowMs, observedProcedure);
        }

        // Steady Break Mode: TrueStop NEVER moves without an execution step.
        // Any change in ActiveCodePane is a non-execution jump (for example clicking Show in the
        // native VBE Call Stack dialog or Show Next Statement).
        if (observedPane is { } moved && !moved.Matches(LastObservedPane))
        {
            LastObservedPane = moved;
            var returnedToTrueStop = TrueStop is { } stop && moved.Matches(stop);

            if (returnedToTrueStop)
            {
                ViewingFrameIndex = 0;
            }

            return new BreakPollDecision(
                StopChanged: false,
                PaneNavigationChanged: true,
                ShouldFollowCaret: true,
                ShouldRepublishCallStack: false,
                IsNonExecutionJump: !returnedToTrueStop,
                ReturnedToTrueStop: returnedToTrueStop
            );
        }

        return new BreakPollDecision(
            StopChanged: false,
            PaneNavigationChanged: false,
            ShouldFollowCaret: false,
            ShouldRepublishCallStack: false,
            IsNonExecutionJump: false,
            ReturnedToTrueStop: false
        );
    }

    private BreakPollDecision EvaluatePendingStep(BreakLocation? observedPane, long nowMs, string? observedProcedure)
    {
        var baseline = _preStepObservedPane ?? TrueStop;
        var paneMovedFromBaseline = observedPane is { } current && !current.Matches(baseline);
        var wasViewingDifferentLocation = baseline is { } baseLoc && TrueStop is { } stop && !baseLoc.Matches(stop);
        var timeoutMs = wasViewingDifferentLocation ? InspectedLocationStepTimeoutMs : SameLocationStepTimeoutMs;
        var timedOut = nowMs - _pendingStepArmedAtMs >= timeoutMs;

        if (paneMovedFromBaseline)
        {
            PendingStep = false;
            PendingStepIsSetNextStatement = false;
            _preStepObservedPane = null;
            TrueStop = observedPane;
            SetTrueStopProcedure(observedProcedure);
            LastObservedPane = observedPane;
            ViewingFrameIndex = 0;

            return new BreakPollDecision(
                StopChanged: true,
                PaneNavigationChanged: true,
                ShouldFollowCaret: true,
                ShouldRepublishCallStack: true,
                IsNonExecutionJump: false,
                ReturnedToTrueStop: false
            );
        }

        if (timedOut)
        {
            PendingStep = false;
            PendingStepIsSetNextStatement = false;
            _preStepObservedPane = null;

            // If the developer was inspecting a caller frame and the pane never moved away from
            // that caller line, do not overwrite TrueStop with the caller line.
            if (wasViewingDifferentLocation)
            {
                return new BreakPollDecision(
                    StopChanged: false,
                    PaneNavigationChanged: false,
                    ShouldFollowCaret: false,
                    ShouldRepublishCallStack: false,
                    IsNonExecutionJump: false,
                    ReturnedToTrueStop: false
                );
            }

            // Stepping onto the same line (for example a single-line loop): confirm TrueStop.
            if (observedPane is not null)
            {
                TrueStop = observedPane;
                SetTrueStopProcedure(observedProcedure);
                LastObservedPane = observedPane;
            }

            ViewingFrameIndex = 0;
            return new BreakPollDecision(
                StopChanged: true,
                PaneNavigationChanged: false,
                ShouldFollowCaret: false,
                ShouldRepublishCallStack: true,
                IsNonExecutionJump: false,
                ReturnedToTrueStop: false
            );
        }

        return new BreakPollDecision(
            StopChanged: false,
            PaneNavigationChanged: false,
            ShouldFollowCaret: false,
            ShouldRepublishCallStack: false,
            IsNonExecutionJump: false,
            ReturnedToTrueStop: false
        );
    }

    private BreakPollDecision EvaluatePendingSetNextStatement(
        BreakLocation? observedPane,
        long nowMs,
        string? observedProcedure,
        bool observedLineCanCarryStatement
    )
    {
        var movedFromTrueStop = observedPane is { } current && !current.Matches(TrueStop);
        var timedOut = nowMs - _pendingStepArmedAtMs >= SameLocationStepTimeoutMs;

        if (!movedFromTrueStop && !timedOut)
        {
            return new BreakPollDecision(
                StopChanged: false,
                PaneNavigationChanged: false,
                ShouldFollowCaret: false,
                ShouldRepublishCallStack: false,
                IsNonExecutionJump: false,
                ReturnedToTrueStop: false
            );
        }

        PendingStep = false;
        PendingStepIsSetNextStatement = false;
        PendingStepIsRunToCursor = false;
        _preStepObservedPane = null;

        if (observedPane is not { } candidate)
        {
            return new BreakPollDecision(
                StopChanged: false,
                PaneNavigationChanged: false,
                ShouldFollowCaret: false,
                ShouldRepublishCallStack: false,
                IsNonExecutionJump: false,
                ReturnedToTrueStop: false
            );
        }

        // VBA's Set Next Statement can only move within the currently executing procedure on an
        // executable line. If VBE7 refused a cross-module, cross-procedure, or non-executable
        // target, keep TrueStop on the real executing statement.
        var sameModule = TrueStop is null || TrueStop.Value.MatchesModule(candidate.ProjectId, candidate.Module);
        var sameProcedure = TrueStopProcedure is null
            || string.IsNullOrWhiteSpace(observedProcedure)
            || string.Equals(TrueStopProcedure, observedProcedure.Trim(), StringComparison.OrdinalIgnoreCase);

        if (!sameModule || !sameProcedure || !observedLineCanCarryStatement)
        {
            LastObservedPane = candidate;
            return new BreakPollDecision(
                StopChanged: false,
                PaneNavigationChanged: false,
                ShouldFollowCaret: false,
                ShouldRepublishCallStack: false,
                IsNonExecutionJump: false,
                ReturnedToTrueStop: false
            );
        }

        TrueStop = candidate;
        SetTrueStopProcedure(observedProcedure ?? TrueStopProcedure);
        LastObservedPane = candidate;
        ViewingFrameIndex = 0;

        return new BreakPollDecision(
            StopChanged: true,
            PaneNavigationChanged: movedFromTrueStop,
            ShouldFollowCaret: movedFromTrueStop,
            ShouldRepublishCallStack: true,
            IsNonExecutionJump: false,
            ReturnedToTrueStop: false
        );
    }

    private BreakPollDecision EvaluatePendingRunToCursor(
        BreakLocation? observedPane,
        long nowMs,
        string? observedProcedure,
        bool observedLineCanCarryStatement
    )
    {
        var baseline = _preStepObservedPane ?? TrueStop;
        var paneMovedFromBaseline = observedPane is { } moved && !moved.Matches(baseline);
        var timedOut = nowMs - _pendingStepArmedAtMs >= SameLocationStepTimeoutMs;

        // If execution hit an earlier breakpoint before reaching the cursor, VBE7 moved the pane
        // off the cursor target line; accept that stop immediately.
        if (!paneMovedFromBaseline && !timedOut)
        {
            return new BreakPollDecision(
                StopChanged: false,
                PaneNavigationChanged: false,
                ShouldFollowCaret: false,
                ShouldRepublishCallStack: false,
                IsNonExecutionJump: false,
                ReturnedToTrueStop: false
            );
        }

        PendingStep = false;
        PendingStepIsSetNextStatement = false;
        PendingStepIsRunToCursor = false;
        _preStepObservedPane = null;

        if (observedPane is not { } candidate || (!paneMovedFromBaseline && !observedLineCanCarryStatement))
        {
            if (observedPane is { } keepObs)
            {
                LastObservedPane = keepObs;
            }

            return new BreakPollDecision(
                StopChanged: false,
                PaneNavigationChanged: false,
                ShouldFollowCaret: false,
                ShouldRepublishCallStack: false,
                IsNonExecutionJump: false,
                ReturnedToTrueStop: false
            );
        }

        var movedFromTrueStop = !candidate.Matches(TrueStop);
        TrueStop = candidate;
        SetTrueStopProcedure(observedProcedure);
        LastObservedPane = candidate;
        ViewingFrameIndex = 0;

        return new BreakPollDecision(
            StopChanged: true,
            PaneNavigationChanged: movedFromTrueStop,
            ShouldFollowCaret: movedFromTrueStop,
            ShouldRepublishCallStack: true,
            IsNonExecutionJump: false,
            ReturnedToTrueStop: false
        );
    }
}
