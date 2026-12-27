using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class DesignerRunGuardTests
{
    [Fact]
    public void ShouldBlockDesignerAccessAllowsWhenIdleAndPastLaunchGrace() =>
        Assert.False(
            DesignerRunGuard.ShouldBlockDesignerAccess(
                anyProjectExecuting: false,
                runningFormVisible: false,
                designerRunStanding: false,
                nowMs: 5000,
                lastExecutionLaunchMs: 3500
            )
        );

    [Fact]
    public void ShouldBlockDesignerAccessBlocksWhenAnyProjectExecuting() =>
        Assert.True(
            DesignerRunGuard.ShouldBlockDesignerAccess(
                anyProjectExecuting: true,
                runningFormVisible: false,
                designerRunStanding: false,
                nowMs: 5000,
                lastExecutionLaunchMs: 0,
                ignoreRecentLaunch: true
            )
        );

    [Fact]
    public void ShouldBlockDesignerAccessBlocksWhenRuntimeUserFormIsVisible() =>
        Assert.True(
            DesignerRunGuard.ShouldBlockDesignerAccess(
                anyProjectExecuting: false,
                runningFormVisible: true,
                designerRunStanding: false,
                nowMs: 5000,
                lastExecutionLaunchMs: 0,
                ignoreRecentLaunch: true
            )
        );

    [Fact]
    public void ShouldBlockDesignerAccessBlocksDuringPostRunLaunchGrace()
    {
        Assert.True(
            DesignerRunGuard.ShouldBlockDesignerAccess(
                anyProjectExecuting: false,
                runningFormVisible: false,
                designerRunStanding: false,
                nowMs: 1200,
                lastExecutionLaunchMs: 1000
            )
        );

        Assert.False(
            DesignerRunGuard.ShouldBlockDesignerAccess(
                anyProjectExecuting: false,
                runningFormVisible: false,
                designerRunStanding: false,
                nowMs: 1200,
                lastExecutionLaunchMs: 1000,
                ignoreRecentLaunch: true
            )
        );
    }

    [Fact]
    public void EvaluateDesignerRunStandingKeepsStandingPastDeadlineWhileModelessFormIsVisible()
    {
        var action = DesignerRunGuard.EvaluateDesignerRunStanding(
            targetProjectExecuting: false,
            runningFormVisible: true,
            sawRun: false,
            nowMs: 9000,
            deadlineMs: 3000
        );

        Assert.Equal(DesignerRunGuard.StandingAction.Running, action);
    }

    [Fact]
    public void EvaluateDesignerRunStandingPutsBackDownOnceFormClosesAfterRunning()
    {
        var action = DesignerRunGuard.EvaluateDesignerRunStanding(
            targetProjectExecuting: false,
            runningFormVisible: false,
            sawRun: true,
            nowMs: 2500,
            deadlineMs: 3000
        );

        Assert.Equal(DesignerRunGuard.StandingAction.PutBackDown, action);
    }

    [Fact]
    public void EvaluateDesignerRunStandingWaitsBeforeDeadlineAndPutsDownAfterDeadlineIfNeverStarted()
    {
        Assert.Equal(
            DesignerRunGuard.StandingAction.WaitForStart,
            DesignerRunGuard.EvaluateDesignerRunStanding(
                targetProjectExecuting: false,
                runningFormVisible: false,
                sawRun: false,
                nowMs: 2500,
                deadlineMs: 3000
            )
        );

        Assert.Equal(
            DesignerRunGuard.StandingAction.PutBackDown,
            DesignerRunGuard.EvaluateDesignerRunStanding(
                targetProjectExecuting: false,
                runningFormVisible: false,
                sawRun: false,
                nowMs: 3001,
                deadlineMs: 3000
            )
        );
    }
}
