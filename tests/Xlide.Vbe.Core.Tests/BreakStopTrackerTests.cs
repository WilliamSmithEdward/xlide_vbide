using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class BreakStopTrackerTests
{
    private const string ProjectId = "proj-debug";

    [Fact]
    public void EnterBreakSetsTrueStopAndFollowsCaret()
    {
        var tracker = new BreakStopTracker();
        var stop = new BreakLocation(ProjectId, "Module1", 10);

        var decision = tracker.OnBreakPoll(stop, nowMs: 1000, observedProcedure: "ProcC");

        Assert.True(tracker.InBreak);
        Assert.Equal(stop, tracker.TrueStop);
        Assert.Equal("ProcC", tracker.TrueStopProcedure);
        Assert.Equal(stop, tracker.LastObservedPane);
        Assert.Equal(0, tracker.ViewingFrameIndex);
        Assert.True(decision.StopChanged);
        Assert.True(decision.ShouldFollowCaret);
        Assert.True(decision.ShouldRepublishCallStack);
        Assert.Equal(10, tracker.CurrentLineForShownModule(ProjectId, "Module1", markerCarries: true));
    }

    [Fact]
    public void NativeCallStackShowSameModuleCallerMovesCaretWithoutMovingTrueStop()
    {
        var tracker = new BreakStopTracker();
        var procC = new BreakLocation(ProjectId, "Module1", 10);
        var procB = new BreakLocation(ProjectId, "Module1", 6);

        _ = tracker.OnBreakPoll(procC, nowMs: 1000, observedProcedure: "ProcC");

        // User opens VBE7's native Call Stack dialog, selects ProcB, and clicks Show.
        var decision = tracker.OnBreakPoll(procB, nowMs: 1500, observedProcedure: "ProcB");

        Assert.Equal(procC, tracker.TrueStop);
        Assert.Equal("ProcC", tracker.TrueStopProcedure);
        Assert.Equal(procB, tracker.LastObservedPane);
        Assert.False(decision.StopChanged);
        Assert.True(decision.PaneNavigationChanged);
        Assert.True(decision.ShouldFollowCaret);
        Assert.False(decision.ShouldRepublishCallStack);
        Assert.True(decision.IsNonExecutionJump);
        Assert.False(decision.ReturnedToTrueStop);
        // Yellow marker stays on line 10 while caret moves to line 6.
        Assert.Equal(10, tracker.CurrentLineForShownModule(ProjectId, "Module1", markerCarries: true));

        // Subsequent poll ticks remain completely stable on line 10.
        var steady = tracker.OnBreakPoll(procB, nowMs: 5500, observedProcedure: "ProcB");
        Assert.False(steady.StopChanged);
        Assert.False(steady.PaneNavigationChanged);
        Assert.False(steady.ShouldFollowCaret);
        Assert.Equal(10, tracker.CurrentLineForShownModule(ProjectId, "Module1", markerCarries: true));
    }

    [Fact]
    public void NativeCallStackShowDifferentModuleCallerHidesMarkerOnCallerAndRestoresOnTrueStopModule()
    {
        var tracker = new BreakStopTracker();
        var procC = new BreakLocation(ProjectId, "ModCallee", 10);
        var caller = new BreakLocation(ProjectId, "ModCaller", 4);

        _ = tracker.OnBreakPoll(procC, nowMs: 1000, observedProcedure: "ProcC");
        var decision = tracker.OnBreakPoll(caller, nowMs: 1400, observedProcedure: "OuterEntry");

        Assert.Equal(procC, tracker.TrueStop);
        Assert.True(decision.PaneNavigationChanged);
        Assert.True(decision.ShouldFollowCaret);
        Assert.False(decision.StopChanged);
        Assert.False(decision.ShouldRepublishCallStack);
        Assert.True(decision.IsNonExecutionJump);

        // No fake yellow marker on ModCaller; true marker returns when viewing ModCallee.
        Assert.Null(tracker.CurrentLineForShownModule(ProjectId, "ModCaller", markerCarries: true));
        Assert.Equal(10, tracker.CurrentLineForShownModule(ProjectId, "ModCallee", markerCarries: true));
    }

    [Fact]
    public void NativeCallStackShowBackToTopFrameResetsViewingFrameAndFollowsCaret()
    {
        var tracker = new BreakStopTracker();
        var procC = new BreakLocation(ProjectId, "Module1", 10);
        var procB = new BreakLocation(ProjectId, "Module1", 6);

        _ = tracker.OnBreakPoll(procC, nowMs: 1000, observedProcedure: "ProcC");
        _ = tracker.OnBreakPoll(procB, nowMs: 1200, observedProcedure: "ProcB");
        tracker.SetViewingFrameIndex(2);

        var back = tracker.OnBreakPoll(procC, nowMs: 1500, observedProcedure: "ProcC");

        Assert.Equal(procC, tracker.TrueStop);
        Assert.Equal(0, tracker.ViewingFrameIndex);
        Assert.False(back.StopChanged);
        Assert.True(back.PaneNavigationChanged);
        Assert.True(back.ShouldFollowCaret);
        Assert.False(back.IsNonExecutionJump);
        Assert.True(back.ReturnedToTrueStop);
    }

    [Fact]
    public void StepIntoAfterNativeCallStackShowWaitsForStepThenUpdatesTrueStop()
    {
        var tracker = new BreakStopTracker();
        var procC10 = new BreakLocation(ProjectId, "Module1", 10);
        var procB6 = new BreakLocation(ProjectId, "Module1", 6);
        var procC11 = new BreakLocation(ProjectId, "Module1", 11);

        _ = tracker.OnBreakPoll(procC10, nowMs: 1000, observedProcedure: "ProcC");
        _ = tracker.OnBreakPoll(procB6, nowMs: 1200, observedProcedure: "ProcB");

        // User presses F8 while viewing ProcB line 6.
        tracker.NoteExecutionStep(nowMs: 1400);

        // First poll arrives while VBE7's pane is still on ProcB line 6 before the posted F8 runs.
        var preLand = tracker.OnBreakPoll(procB6, nowMs: 1440, observedProcedure: "ProcB");
        Assert.True(tracker.PendingStep);
        Assert.Equal(procC10, tracker.TrueStop);
        Assert.False(preLand.StopChanged);
        Assert.False(preLand.ShouldRepublishCallStack);

        // Next poll sees VBE7 landed on ProcC line 11.
        var landed = tracker.OnBreakPoll(procC11, nowMs: 1480, observedProcedure: "ProcC");
        Assert.False(tracker.PendingStep);
        Assert.Equal(procC11, tracker.TrueStop);
        Assert.Equal(0, tracker.ViewingFrameIndex);
        Assert.True(landed.StopChanged);
        Assert.True(landed.ShouldFollowCaret);
        Assert.True(landed.ShouldRepublishCallStack);
        Assert.Equal(11, tracker.CurrentLineForShownModule(ProjectId, "Module1", markerCarries: true));
    }

    [Fact]
    public void StepTimeoutWhileViewingCallerDoesNotOverwriteTrueStopWithCaller()
    {
        var tracker = new BreakStopTracker();
        var procC10 = new BreakLocation(ProjectId, "Module1", 10);
        var procB6 = new BreakLocation(ProjectId, "Module1", 6);

        _ = tracker.OnBreakPoll(procC10, nowMs: 1000, observedProcedure: "ProcC");
        _ = tracker.OnBreakPoll(procB6, nowMs: 1200, observedProcedure: "ProcB");

        tracker.NoteExecutionStep(nowMs: 1400);

        // Even after timeout, if VBE7 never left ProcB:6, TrueStop must remain ProcC:10.
        var afterTimeout = tracker.OnBreakPoll(procB6, nowMs: 2600, observedProcedure: "ProcB");
        Assert.False(tracker.PendingStep);
        Assert.Equal(procC10, tracker.TrueStop);
        Assert.False(afterTimeout.StopChanged);
        Assert.False(afterTimeout.ShouldRepublishCallStack);
    }

    [Fact]
    public void StepIntoSameLineLoopAtTrueStopSettlesAfterShortTimeout()
    {
        var tracker = new BreakStopTracker();
        var loopLine = new BreakLocation(ProjectId, "Module1", 12);

        _ = tracker.OnBreakPoll(loopLine, nowMs: 1000, observedProcedure: "ProcC");
        tracker.NoteExecutionStep(nowMs: 1200);

        var waiting = tracker.OnBreakPoll(
            loopLine,
            nowMs: 1200 + BreakStopTracker.SameLocationStepTimeoutMs - 50,
            observedProcedure: "ProcC"
        );
        Assert.True(tracker.PendingStep);
        Assert.False(waiting.StopChanged);

        var settled = tracker.OnBreakPoll(
            loopLine,
            nowMs: 1200 + BreakStopTracker.SameLocationStepTimeoutMs,
            observedProcedure: "ProcC"
        );
        Assert.False(tracker.PendingStep);
        Assert.Equal(loopLine, tracker.TrueStop);
        Assert.True(settled.StopChanged);
        Assert.True(settled.ShouldRepublishCallStack);
    }

    [Fact]
    public void SlowStepLandingWithinTimeoutStillAdvancesTrueStop()
    {
        var tracker = new BreakStopTracker();
        var stop12 = new BreakLocation(ProjectId, "Module1", 12);
        var stop13 = new BreakLocation(ProjectId, "Module1", 13);

        _ = tracker.OnBreakPoll(stop12, nowMs: 1000, observedProcedure: "ComputeSubtotal");
        tracker.NoteExecutionStep(nowMs: 1100);

        // First poll arrives 160ms later while VBE7 has not moved off line 12 yet.
        var notYet = tracker.OnBreakPoll(stop12, nowMs: 1260, observedProcedure: "ComputeSubtotal");
        Assert.True(tracker.PendingStep);
        Assert.False(notYet.StopChanged);
        Assert.Equal(stop12, tracker.TrueStop);

        // VBE7 lands on the second Stop line at 1320ms; TrueStop must advance to line 13.
        var landed = tracker.OnBreakPoll(stop13, nowMs: 1320, observedProcedure: "ComputeSubtotal");
        Assert.False(tracker.PendingStep);
        Assert.True(landed.StopChanged);
        Assert.True(landed.ShouldFollowCaret);
        Assert.Equal(stop13, tracker.TrueStop);
        Assert.Equal(13, tracker.CurrentLineForShownModule(ProjectId, "Module1", markerCarries: true));
    }

    [Fact]
    public void SetNextStatementValidSameProcedureUpdatesTrueStopEvenAfterGoTo()
    {
        var tracker = new BreakStopTracker();
        var stop10 = new BreakLocation(ProjectId, "Module1", 10);
        var target11 = new BreakLocation(ProjectId, "Module1", 11);

        _ = tracker.OnBreakPoll(stop10, nowMs: 1000, observedProcedure: "ProcC");

        // Mirrors debugger-features.mjs: GoTo moves pane to line 11, then SetNextStatement runs.
        tracker.NoteSurfaceNavigation(target11);
        Assert.Equal(stop10, tracker.TrueStop);

        tracker.NoteExecutionStep(nowMs: 1300, isSetNextStatement: true);
        var moved = tracker.OnBreakPoll(
            target11,
            nowMs: 1330,
            observedProcedure: "ProcC",
            observedLineCanCarryStatement: true
        );

        Assert.False(tracker.PendingStep);
        Assert.Equal(target11, tracker.TrueStop);
        Assert.True(moved.StopChanged);
        Assert.True(moved.ShouldRepublishCallStack);
        Assert.Equal(11, tracker.CurrentLineForShownModule(ProjectId, "Module1", markerCarries: true));
    }

    [Fact]
    public void SetNextStatementRefusedDifferentProcedureOrModuleKeepsTrueStop()
    {
        var tracker = new BreakStopTracker();
        var stop10 = new BreakLocation(ProjectId, "Module1", 10);
        var wrongProc = new BreakLocation(ProjectId, "Module1", 6);

        _ = tracker.OnBreakPoll(stop10, nowMs: 1000, observedProcedure: "ProcC");
        tracker.NoteExecutionStep(nowMs: 1300, isSetNextStatement: true);

        var refused = tracker.OnBreakPoll(
            wrongProc,
            nowMs: 1350,
            observedProcedure: "ProcB",
            observedLineCanCarryStatement: true
        );

        Assert.False(tracker.PendingStep);
        Assert.Equal(stop10, tracker.TrueStop);
        Assert.False(refused.StopChanged);
        Assert.False(refused.ShouldRepublishCallStack);
        Assert.Equal(10, tracker.CurrentLineForShownModule(ProjectId, "Module1", markerCarries: true));
    }

    [Fact]
    public void SurfaceNavigationGoToAndTabSwitchDoNotMoveTrueStopOrFightCaret()
    {
        var tracker = new BreakStopTracker();
        var stop10 = new BreakLocation(ProjectId, "Module1", 10);
        var goTo2 = new BreakLocation(ProjectId, "Module1", 2);

        _ = tracker.OnBreakPoll(stop10, nowMs: 1000, observedProcedure: "ProcC");
        tracker.NoteSurfaceNavigation(goTo2);

        var poll = tracker.OnBreakPoll(goTo2, nowMs: 1200, observedProcedure: "ProcA");

        Assert.Equal(stop10, tracker.TrueStop);
        Assert.False(poll.StopChanged);
        Assert.False(poll.PaneNavigationChanged);
        Assert.False(poll.ShouldFollowCaret);
        Assert.Equal(10, tracker.CurrentLineForShownModule(ProjectId, "Module1", markerCarries: true));
    }

    [Fact]
    public void NativeVbeModeReacquiresTrueStopOnReturn()
    {
        var tracker = new BreakStopTracker();
        var stop10 = new BreakLocation(ProjectId, "Module1", 10);
        var stepped11 = new BreakLocation(ProjectId, "Module1", 11);

        _ = tracker.OnBreakPoll(stop10, nowMs: 1000, observedProcedure: "ProcC");
        _ = tracker.OnBreakPoll(stepped11, nowMs: 1500, inNativeVbeMode: true, observedProcedure: "ProcC");
        tracker.NoteReturnedFromNativeVbe();

        var returned = tracker.OnBreakPoll(stepped11, nowMs: 1800, inNativeVbeMode: false, observedProcedure: "ProcC");

        Assert.Equal(stepped11, tracker.TrueStop);
        Assert.True(returned.StopChanged);
        Assert.True(returned.ShouldRepublishCallStack);
    }

    [Fact]
    public void TransientRunModeBlipDuringCrossModuleNativeShowHoldsBreakAndPreservesTrueStop()
    {
        var tracker = new BreakStopTracker();
        var procC = new BreakLocation(ProjectId, "ModCallee", 10);
        var caller = new BreakLocation(ProjectId, "ModCaller", 4);

        _ = tracker.OnBreakPoll(procC, nowMs: 1000, observedProcedure: "ProcC");

        // VBE7 briefly reports RunMode (~13ms) while closing native Call Stack dialog and
        // activating a caller pane in another module (#573).
        Assert.False(tracker.ShouldLeaveBreakOnRunMode(nowMs: 1500));
        Assert.False(tracker.ShouldLeaveBreakOnRunMode(nowMs: 1520));
        Assert.True(tracker.InBreak);
        Assert.Equal(procC, tracker.TrueStop);

        // Next tick reads BreakMode on ModCaller:4; TrueStop must remain ModCallee:10.
        var decision = tracker.OnBreakPoll(caller, nowMs: 1530, observedProcedure: "OuterEntry");
        Assert.Equal(procC, tracker.TrueStop);
        Assert.True(decision.PaneNavigationChanged);
        Assert.True(decision.IsNonExecutionJump);
        Assert.False(decision.StopChanged);
        Assert.Null(tracker.CurrentLineForShownModule(ProjectId, "ModCaller", markerCarries: true));
        Assert.Equal(10, tracker.CurrentLineForShownModule(ProjectId, "ModCallee", markerCarries: true));
    }

    [Fact]
    public void SustainedRunModeOrPendingStepLeavesBreakCleanly()
    {
        var tracker = new BreakStopTracker();
        var procC = new BreakLocation(ProjectId, "Module1", 10);

        _ = tracker.OnBreakPoll(procC, nowMs: 1000, observedProcedure: "ProcC");

        // Sustained RunMode beyond debounce window genuinely leaves Break Mode.
        Assert.False(tracker.ShouldLeaveBreakOnRunMode(nowMs: 1200));
        Assert.True(tracker.ShouldLeaveBreakOnRunMode(nowMs: 1200 + BreakStopTracker.TransientRunDebounceMs));

        // Explicit execution step leaves Break Mode immediately on RunMode with zero delay.
        _ = tracker.OnBreakPoll(procC, nowMs: 2000, observedProcedure: "ProcC");
        tracker.NoteExecutionStep(nowMs: 2100);
        Assert.True(tracker.ShouldLeaveBreakOnRunMode(nowMs: 2105));
    }

    [Fact]
    public void LeaveBreakClearsAllState()
    {
        var tracker = new BreakStopTracker();
        _ = tracker.OnBreakPoll(new BreakLocation(ProjectId, "Module1", 10), nowMs: 1000, observedProcedure: "ProcC");

        tracker.OnLeaveBreak();

        Assert.False(tracker.InBreak);
        Assert.Null(tracker.TrueStop);
        Assert.Null(tracker.TrueStopProcedure);
        Assert.Null(tracker.LastObservedPane);
        Assert.False(tracker.PendingStep);
        Assert.Null(tracker.CurrentLineForShownModule(ProjectId, "Module1", markerCarries: true));
    }
}
