using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class FocusReclaimPolicyTests
{
    private static FocusReclaimSnapshot BaselineStolen(
        nint focusedWindow = 0x1234,
        long nowMs = 1000,
        long lastReclaimAtMs = 0,
        nint lastReclaimedFrom = 0
    ) =>
        new(
            Stopped: false,
            NativeVbeMode: false,
            SurfaceShown: true,
            SurfaceReady: true,
            FrameVisible: true,
            FrameEnabled: true,
            FrameIsForeground: true,
            NativeUnlockActive: false,
            NativeImmediateOpen: false,
            SelectingCallStackFrame: false,
            ProbingCallStack: false,
            ImmediateEvaluating: false,
            CodePanesHeld: false,
            DesignerRunStanding: false,
            InBreak: true,
            InMenuOrMoveSize: false,
            FocusInsideOverlay: false,
            FocusTrappedInFrame: true,
            FocusedWindow: focusedWindow,
            NowMs: nowMs,
            LastReclaimAtMs: lastReclaimAtMs,
            LastReclaimedFrom: lastReclaimedFrom
        );

    [Fact]
    public void ReclaimsWhenVbaWindowStoleFocusInForegroundFrame()
    {
        var state = BaselineStolen();
        Assert.True(FocusReclaimPolicy.ShouldReclaim(in state));
    }

    [Fact]
    public void DoesNotDisturbFocusAlreadyInsideOverlay()
    {
        var state = BaselineStolen() with { FocusInsideOverlay = true };
        Assert.False(FocusReclaimPolicy.ShouldReclaim(in state));
    }

    [Fact]
    public void DoesNotReclaimWhenAnotherTopLevelWindowOrModalDialogIsActive()
    {
        var excelForeground = BaselineStolen() with { FrameIsForeground = false };
        var modalDialogOpen = BaselineStolen() with { FrameEnabled = false };
        var frameHidden = BaselineStolen() with { FrameVisible = false };
        var floatingOwnedWindowFocused = BaselineStolen() with { FocusTrappedInFrame = false };

        Assert.False(FocusReclaimPolicy.ShouldReclaim(in excelForeground));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(in modalDialogOpen));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(in frameHidden));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(in floatingOwnedWindowFocused));
    }

    [Fact]
    public void DoesNotReclaimDuringNativeModesOrTransientProbesOrMenuMoveSize()
    {
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { Stopped = true }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { NativeVbeMode = true }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { SurfaceShown = false }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { SurfaceReady = false }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { NativeUnlockActive = true }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { NativeImmediateOpen = true }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { SelectingCallStackFrame = true }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { ProbingCallStack = true }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { ImmediateEvaluating = true }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { CodePanesHeld = true }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(BaselineStolen() with { InMenuOrMoveSize = true }));

        // Launching a UserForm from Designer holds native focus briefly in Design Mode,
        // but once execution hits Stop/Break Mode, focus must return to XLIDE.
        var designerLaunch = BaselineStolen() with
        {
            DesignerRunStanding = true,
            InBreak = false
        };
        var designerBreak = BaselineStolen() with
        {
            DesignerRunStanding = true,
            InBreak = true
        };
        Assert.False(FocusReclaimPolicy.ShouldReclaim(in designerLaunch));
        Assert.True(FocusReclaimPolicy.ShouldReclaim(in designerBreak));
    }

    [Fact]
    public void CooldownPreventsSpinAgainstSameWindowUntilCooldownElapsesOrOverlayRegainsFocus()
    {
        var immediateRetry = BaselineStolen(
            focusedWindow: 0x1234,
            nowMs: 1020,
            lastReclaimAtMs: 1000,
            lastReclaimedFrom: 0x1234
        );
        Assert.False(FocusReclaimPolicy.ShouldReclaim(in immediateRetry));

        var afterCooldown = BaselineStolen(
            focusedWindow: 0x1234,
            nowMs: 1000 + FocusReclaimPolicy.RepeatStolenWindowCooldownMs,
            lastReclaimAtMs: 1000,
            lastReclaimedFrom: 0x1234
        );
        Assert.True(FocusReclaimPolicy.ShouldReclaim(in afterCooldown));

        // After focus returns to the overlay, LastReclaimAtMs is cleared to 0 so rapid F8 stepping reclaims
        // immediately.
        var rapidNextStep = BaselineStolen(
            focusedWindow: 0x1234,
            nowMs: 1015,
            lastReclaimAtMs: 0,
            lastReclaimedFrom: 0
        );
        Assert.True(FocusReclaimPolicy.ShouldReclaim(in rapidNextStep));

        // A steal by a different covered window is reclaimed immediately without waiting.
        var differentWindow = BaselineStolen(
            focusedWindow: 0x5678,
            nowMs: 1010,
            lastReclaimAtMs: 1000,
            lastReclaimedFrom: 0x1234
        );
        Assert.True(FocusReclaimPolicy.ShouldReclaim(in differentWindow));
    }

    [Fact]
    public void ReclaimsFromOffScreenGhostPaletteOnlyWhenSafe()
    {
        // Confirming Add Watch activates VBE7's invisible off-screen Watches VBFloatingPalette,
        // so FrameIsForeground and FocusTrappedInFrame are both false while ForegroundOnGhostPalette
        // is true. XLIDE must reclaim focus back to the frame and surface.
        var ghostPaletteForeground = BaselineStolen(focusedWindow: 0x9999) with
        {
            FrameIsForeground = false,
            FocusTrappedInFrame = false,
            ForegroundOnGhostPalette = true
        };
        Assert.True(FocusReclaimPolicy.ShouldReclaim(in ghostPaletteForeground));

        // Never fight a modal dialog that disabled the frame, or Native VBE Mode where the
        // floating Watch/Locals palette is visible and user-interactive.
        Assert.False(FocusReclaimPolicy.ShouldReclaim(ghostPaletteForeground with { FrameEnabled = false }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(ghostPaletteForeground with { NativeVbeMode = true }));
        Assert.False(FocusReclaimPolicy.ShouldReclaim(ghostPaletteForeground with { FrameVisible = false }));
    }
}
