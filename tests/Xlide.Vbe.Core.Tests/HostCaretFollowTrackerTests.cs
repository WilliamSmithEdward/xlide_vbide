using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class HostCaretFollowTrackerTests
{
    [Fact]
    public void AccessOMainForegroundBounceAfterCaretMoveDoesNotPoisonBaseline()
    {
        // Exact sequence captured from live Microsoft Access Build Event (Issue #686):
        // 1) XLIDE settled on Form_FormManyButtons line 59 (Command18_Click).
        // 2) User clicks Build Event on Command0 in Access.
        // 3) Access moves VBE7's ActiveCodePane caret to line 5 FIRST.
        // 4) Access briefly brings OMain forward 1-2ms BEFORE bringing wndclass_desked_gsk forward.
        // 5) CameForward(OMain) reads line 5; it must NOT overwrite the line 59 baseline.
        var tracker = new HostCaretFollowTracker();
        var cmd18 = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 59, 1, 59, 1);
        var cmd0 = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 5, 1, 5, 1);

        tracker.RecordBaseline(cmd18);

        // Access briefly activates OMain after VBE caret is already at line 5.
        tracker.OnHostWindowCameForward(cmd0);
        // 1ms later, VBE frame comes forward.
        tracker.OnEditorFrameCameForward(nowMs: 1000);

        var decision = tracker.Evaluate(
            cmd0,
            shownModule: "Form_FormManyButtons",
            shownProjectId: "proj:acc",
            showingNonCodeTab: false,
            hasUnwritten: false,
            nowMs: 1150
        );

        Assert.Equal(HostCaretFollowActionKind.MoveCaret, decision.Kind);
        Assert.Equal(cmd0, decision.Target);
    }

    [Fact]
    public void FirstOpenBuildEventSwitchesModuleAndMovesCaret()
    {
        // XLIDE starts on Pricing@1:1; user clicks Build Event on Command18 -> Form_FormManyButtons@59:1.
        var tracker = new HostCaretFollowTracker();
        var pricing = new HostCaretLocation("proj:acc", "Pricing", 1, 1, 1, 1);
        var cmd18 = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 59, 1, 59, 1);

        tracker.RecordBaseline(pricing);
        tracker.OnHostWindowCameForward(cmd18);
        tracker.OnEditorFrameCameForward(nowMs: 2000);

        // First evaluation sees the surface still showing Pricing -> requests module switch.
        var switchDecision = tracker.Evaluate(
            cmd18,
            shownModule: "Pricing",
            shownProjectId: "proj:acc",
            showingNonCodeTab: false,
            hasUnwritten: false,
            nowMs: 2150
        );
        Assert.Equal(HostCaretFollowActionKind.SwitchModule, switchDecision.Kind);
        Assert.Equal("Form_FormManyButtons", switchDecision.Target?.Module);

        // Immediately after ShowModuleInSurface switches the surface to Form_FormManyButtons,
        // the next evaluation places the caret at line 59.
        var moveDecision = tracker.Evaluate(
            cmd18,
            shownModule: "Form_FormManyButtons",
            shownProjectId: "proj:acc",
            showingNonCodeTab: false,
            hasUnwritten: false,
            nowMs: 2160
        );
        Assert.Equal(HostCaretFollowActionKind.MoveCaret, moveDecision.Kind);
        Assert.Equal(59, moveDecision.Target?.StartLine);
    }

    [Fact]
    public void DelayedCaretMoveAfterInitial150msSettleStillLandsInsideFollowWindow()
    {
        // Large 25-button Access form / Choose Builder -> Code Builder: VBE frame comes forward at
        // t=1000, initial 150ms settle sees the old line, then Access finishes inserting the new
        // stub and moves VBE7's caret at t=420ms.
        var tracker = new HostCaretFollowTracker();
        var before = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 5, 1, 5, 1);
        var after = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 84, 1, 84, 1);

        tracker.RecordBaseline(before);
        tracker.OnHostWindowCameForward(before);
        tracker.OnEditorFrameCameForward(nowMs: 1000);

        // At 150ms settle, Access has not moved the caret yet.
        var early = tracker.Evaluate(before, "Form_FormManyButtons", "proj:acc", false, false, nowMs: 1150);
        Assert.Equal(HostCaretFollowActionKind.None, early.Kind);
        Assert.True(tracker.IsFollowing(1420));

        // At 420ms, Access inserts the stub and moves VBE's caret to line 84.
        var delayed = tracker.Evaluate(after, "Form_FormManyButtons", "proj:acc", false, false, nowMs: 1420);
        Assert.Equal(HostCaretFollowActionKind.MoveCaret, delayed.Kind);
        Assert.Equal(84, delayed.Target?.StartLine);

        // Once the follow window expires, IsFollowing is false so polling returns to idle.
        Assert.False(tracker.IsFollowing(1000 + HostCaretFollowTracker.DefaultFollowWindowMs));
    }

    [Fact]
    public void PlainAltTabRoundTripWithoutHostMoveDoesNotJumpCaret()
    {
        var tracker = new HostCaretFollowTracker();
        var nativeStanding = new HostCaretLocation("proj:xl", "Module1", 1, 1, 1, 1);

        tracker.RecordBaseline(nativeStanding);
        tracker.OnHostWindowCameForward(nativeStanding);
        tracker.OnEditorFrameCameForward(nowMs: 5000);

        var decision = tracker.Evaluate(
            nativeStanding,
            shownModule: "Module1",
            shownProjectId: "proj:xl",
            showingNonCodeTab: false,
            hasUnwritten: false,
            nowMs: 5150
        );

        Assert.Equal(HostCaretFollowActionKind.None, decision.Kind);
    }

    [Fact]
    public void UserInteractionCancelsFollowWindowImmediately()
    {
        var tracker = new HostCaretFollowTracker();
        var before = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 5, 1, 5, 1);
        var moved = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 59, 1, 59, 1);

        tracker.RecordBaseline(before);
        tracker.OnEditorFrameCameForward(nowMs: 1000);
        Assert.True(tracker.IsFollowing(1100));

        tracker.CancelFollow();
        Assert.False(tracker.IsFollowing(1100));

        var decision = tracker.Evaluate(moved, "Form_FormManyButtons", "proj:acc", false, false, nowMs: 1100);
        Assert.Equal(HostCaretFollowActionKind.None, decision.Kind);
    }

    [Fact]
    public void UnwrittenSurfaceEditsDeferHostCaretMoveUntilFlushed()
    {
        var tracker = new HostCaretFollowTracker();
        var before = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 5, 1, 5, 1);
        var moved = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 59, 1, 59, 1);

        tracker.RecordBaseline(before);
        tracker.OnEditorFrameCameForward(nowMs: 1000);

        var blocked = tracker.Evaluate(
            moved,
            "Form_FormManyButtons",
            "proj:acc",
            false,
            hasUnwritten: true,
            nowMs: 1150
        );
        Assert.Equal(HostCaretFollowActionKind.None, blocked.Kind);

        var unblocked = tracker.Evaluate(
            moved,
            "Form_FormManyButtons",
            "proj:acc",
            false,
            hasUnwritten: false,
            nowMs: 1300
        );
        Assert.Equal(HostCaretFollowActionKind.MoveCaret, unblocked.Kind);
        Assert.Equal(59, unblocked.Target?.StartLine);
    }

    [Fact]
    public void TwentyFiveSequentialBuildEventsWithIntermediateBouncesAllLand()
    {
        var tracker = new HostCaretFollowTracker();
        tracker.RecordBaseline(new HostCaretLocation("proj:acc", "Pricing", 1, 1, 1, 1));

        var shownModule = "Pricing";
        long clock = 1000;

        for (var i = 0; i < 25; i++)
        {
            var targetLine = 5 + (i * 6);
            var target = new HostCaretLocation("proj:acc", "Form_FormManyButtons", targetLine, 1, targetLine, 1);

            // Simulate multiple intermediate host/dialog foreground transitions after VBE already moved.
            tracker.OnHostWindowCameForward(target);
            tracker.OnHostWindowCameForward(target);
            tracker.OnEditorFrameCameForward(clock);

            var d1 = tracker.Evaluate(target, shownModule, "proj:acc", false, false, clock + 150);

            if (d1.Kind == HostCaretFollowActionKind.SwitchModule)
            {
                shownModule = d1.Target!.Value.Module;
                d1 = tracker.Evaluate(target, shownModule, "proj:acc", false, false, clock + 160);
            }

            Assert.Equal(HostCaretFollowActionKind.MoveCaret, d1.Kind);
            Assert.Equal(targetLine, d1.Target?.StartLine);
            clock += 500;
        }
    }

    [Fact]
    public void SameButtonClickedAgainAfterIdleCaretSyncReNavigates()
    {
        var tracker = new HostCaretFollowTracker();
        var cmd18 = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 59, 1, 59, 1);
        var userMoved = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 10, 1, 10, 1);

        // First click lands at 59.
        tracker.RecordBaseline(new HostCaretLocation("proj:acc", "Pricing", 1, 1, 1, 1));
        tracker.OnEditorFrameCameForward(1000);
        Assert.Equal(
            HostCaretFollowActionKind.SwitchModule,
            tracker.Evaluate(cmd18, "Pricing", "proj:acc", false, false, 1100).Kind
        );
        Assert.Equal(
            HostCaretFollowActionKind.MoveCaret,
            tracker.Evaluate(cmd18, "Form_FormManyButtons", "proj:acc", false, false, 1110).Kind
        );

        // User moves cursor to line 10 in Monaco -> idle sync updates VBE and baseline to line 10.
        tracker.CancelFollow();
        tracker.RecordBaseline(userMoved);

        // User clicks Build Event on Command18 again -> Access moves VBE back to line 59.
        tracker.OnHostWindowCameForward(cmd18);
        tracker.OnEditorFrameCameForward(3000);
        var second = tracker.Evaluate(cmd18, "Form_FormManyButtons", "proj:acc", false, false, 3150);
        Assert.Equal(HostCaretFollowActionKind.MoveCaret, second.Kind);
        Assert.Equal(59, second.Target?.StartLine);
    }

    [Fact]
    public void ColdStartWithNullBaselineFollowsNonDefaultLine()
    {
        var tracker = new HostCaretFollowTracker();
        var cmd18 = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 59, 1, 59, 1);

        // Cold start: no prior baseline recorded before Build Event brought VBE forward.
        tracker.OnEditorFrameCameForward(1000);
        var decision = tracker.Evaluate(cmd18, "Form_FormManyButtons", "proj:acc", false, false, 1150);

        Assert.Equal(HostCaretFollowActionKind.MoveCaret, decision.Kind);
        Assert.Equal(59, decision.Target?.StartLine);
    }

    [Fact]
    public void PeekModuleSwitchDoesNotConsumeSameModuleCaretMove()
    {
        var tracker = new HostCaretFollowTracker();
        var cmd18 = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 59, 1, 59, 1);
        var cmd0 = new HostCaretLocation("proj:acc", "Form_FormManyButtons", 5, 1, 5, 1);

        tracker.RecordBaseline(cmd18);
        tracker.OnHostWindowCameForward(cmd0);
        tracker.OnEditorFrameCameForward(1000);

        // Pre-resync PeekModuleSwitch returns null because the module already matches,
        // and MUST NOT consume the caret move or overwrite the baseline.
        Assert.Null(tracker.PeekModuleSwitch(cmd0, "Form_FormManyButtons", "proj:acc", 1150));

        var decision = tracker.Evaluate(cmd0, "Form_FormManyButtons", "proj:acc", false, false, 1150);
        Assert.Equal(HostCaretFollowActionKind.MoveCaret, decision.Kind);
        Assert.Equal(5, decision.Target?.StartLine);
    }

    [Theory]
    [InlineData("XlideImmediateScratch")]
    [InlineData("xlideimmediatescratch")]
    [InlineData("XlideTestDispatch")]
    [InlineData("XlideRun001")]
    public void EphemeralGeneratedModulesAreIgnoredWithoutPoisoningBaseline(string ephemeralName)
    {
        var tracker = new HostCaretFollowTracker();
        var runner = new HostCaretLocation("proj:xl", "Runner", 18, 1, 18, 1);
        var scratch = new HostCaretLocation("proj:xl", ephemeralName, 3, 1, 3, 1);

        // Cold-start ephemeral location must not seed baseline.
        tracker.OnHostWindowCameForward(scratch);
        Assert.Null(tracker.Baseline);

        // Real baseline recorded, then Compile Error dialog closes and VBE frame returns
        // foreground while ActiveCodePane sits on the ephemeral scratch module.
        tracker.RecordBaseline(runner);
        tracker.RecordBaseline(scratch);
        Assert.Equal("Runner", tracker.Baseline?.Module);

        tracker.OnEditorFrameCameForward(1000);
        Assert.Null(tracker.PeekModuleSwitch(scratch, "Runner", "proj:xl", 1050));

        var decision = tracker.Evaluate(scratch, "Runner", "proj:xl", false, false, 1050);
        Assert.Equal(HostCaretFollowActionKind.None, decision.Kind);
        Assert.Equal("Runner", tracker.Baseline?.Module);
    }
}
