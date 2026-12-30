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

    [Fact]
    public void ShouldBlockDesignerAccessBlocksWhenDesignerRunStandingEvenIfIgnoreRecentLaunch() =>
        Assert.True(
            DesignerRunGuard.ShouldBlockDesignerAccess(
                anyProjectExecuting: false,
                runningFormVisible: false,
                designerRunStanding: true,
                nowMs: 9000,
                lastExecutionLaunchMs: 0,
                ignoreRecentLaunch: true
            )
        );

    [Theory]
    [InlineData(1000, 1000, 1000, true)]
    [InlineData(1999, 1000, 1000, true)]
    [InlineData(2000, 1000, 1000, false)]
    [InlineData(999, 1000, 1000, false)]
    [InlineData(1050, 0, 1000, false)]
    [InlineData(1250, 1000, 300, true)]
    [InlineData(1300, 1000, 300, false)]
    public void ShouldBlockDesignerAccessHonorsExactLaunchGraceBoundaries(
        long nowMs,
        long lastLaunchMs,
        long graceMs,
        bool expectedBlocked
    ) =>
        Assert.Equal(
            expectedBlocked,
            DesignerRunGuard.ShouldBlockDesignerAccess(
                anyProjectExecuting: false,
                runningFormVisible: false,
                designerRunStanding: false,
                nowMs: nowMs,
                lastExecutionLaunchMs: lastLaunchMs,
                launchGraceMs: graceMs
            )
        );

    [Fact]
    public void EvaluateDesignerRunStandingCoversTargetExecutingAndExactDeadlineBoundary()
    {
        Assert.Equal(
            DesignerRunGuard.StandingAction.Running,
            DesignerRunGuard.EvaluateDesignerRunStanding(
                targetProjectExecuting: true,
                runningFormVisible: false,
                sawRun: false,
                nowMs: 5000,
                deadlineMs: 3000
            )
        );

        Assert.Equal(
            DesignerRunGuard.StandingAction.Running,
            DesignerRunGuard.EvaluateDesignerRunStanding(
                targetProjectExecuting: true,
                runningFormVisible: false,
                sawRun: true,
                nowMs: 2000,
                deadlineMs: 3000
            )
        );

        Assert.Equal(
            DesignerRunGuard.StandingAction.WaitForStart,
            DesignerRunGuard.EvaluateDesignerRunStanding(
                targetProjectExecuting: false,
                runningFormVisible: false,
                sawRun: false,
                nowMs: 3000,
                deadlineMs: 3000
            )
        );
    }

    [Theory]
    [InlineData(2000, 2000, 500, false, true)]
    [InlineData(2499, 2000, 500, false, true)]
    [InlineData(2500, 2000, 500, false, false)]
    [InlineData(2100, 2000, 500, true, false)]
    public void ShouldBlockDesignerAccessHonorsPostFormCloseCooldown(
        long nowMs,
        long lastRunningFormSeenMs,
        long cooldownMs,
        bool ignoreRecentLaunch,
        bool expectedBlocked
    ) =>
        Assert.Equal(
            expectedBlocked,
            DesignerRunGuard.ShouldBlockDesignerAccess(
                anyProjectExecuting: false,
                runningFormVisible: false,
                designerRunStanding: false,
                nowMs: nowMs,
                lastExecutionLaunchMs: 0,
                ignoreRecentLaunch: ignoreRecentLaunch,
                lastRunningFormSeenMs: lastRunningFormSeenMs,
                formCloseCooldownMs: cooldownMs
            )
        );

    [Theory]
    [InlineData(false, false, false, true)]
    [InlineData(true, false, false, false)]
    [InlineData(false, true, false, false)]
    [InlineData(false, false, true, false)]
    [InlineData(true, true, true, false)]
    public void ShouldKeepDesignerDownRespectsNativeVbeStandingAndRunGuards(
        bool nativeVbeMode,
        bool standingForTarget,
        bool designerAccessBlocked,
        bool expected
    ) =>
        Assert.Equal(
            expected,
            DesignerRunGuard.ShouldKeepDesignerDown(nativeVbeMode, standingForTarget, designerAccessBlocked)
        );

    [Fact]
    public void ShouldSuppressNativeToolboxStandsDownInNativeVbeMode()
    {
        Assert.True(DesignerRunGuard.ShouldSuppressNativeToolbox(nativeVbeMode: false));
        Assert.False(DesignerRunGuard.ShouldSuppressNativeToolbox(nativeVbeMode: true));
    }

    [Theory]
    [InlineData(false, false, false, true)]
    [InlineData(true, false, false, false)]
    [InlineData(true, true, false, true)]
    [InlineData(false, true, true, false)]
    [InlineData(true, true, true, false)]
    public void ShouldRunOutsideEditCheckStandsDownPassivelyInNativeVbeMode(
        bool nativeVbeMode,
        bool forceNow,
        bool designerAccessBlocked,
        bool expected
    ) =>
        Assert.Equal(
            expected,
            DesignerRunGuard.ShouldRunOutsideEditCheck(nativeVbeMode, forceNow, designerAccessBlocked)
        );

    [Theory]
    [InlineData(unchecked((int)0x80010001), true)] // RPC_E_CALL_REJECTED
    [InlineData(unchecked((int)0x8001010A), true)] // RPC_E_SERVERCALL_RETRYLATER
    [InlineData(unchecked((int)0x800AC472), true)] // VBA_E_IGNORE
    [InlineData(unchecked((int)0x80010105), true)] // RPC_E_SERVERFAULT
    [InlineData(unchecked((int)0x80010108), true)] // RPC_E_DISCONNECTED
    [InlineData(unchecked((int)0x80004005), false)] // E_FAIL on unrelated add-in project
    [InlineData(unchecked((int)0x80004001), false)] // E_NOTIMPL
    [InlineData(unchecked((int)0x80004002), false)] // E_NOINTERFACE
    [InlineData(unchecked((int)0x80040154), false)] // REGDB_E_CLASSNOTREG
    [InlineData(0, false)]
    public void IsComBusyHResultDistinguishesHostExecutionRejectionFromUnrelatedAddInErrors(int hr, bool expected) =>
        Assert.Equal(expected, DesignerRunGuard.IsComBusyHResult(hr));
}
