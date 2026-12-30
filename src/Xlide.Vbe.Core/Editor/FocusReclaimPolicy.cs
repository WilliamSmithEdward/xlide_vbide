namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Pure host-focus snapshot evaluated by <see cref="FocusReclaimPolicy"/> to decide whether Win32
/// keyboard focus leaked onto the covered native VBE frame or a covered child window (such as
/// <c>VbaWindow</c> when hitting <c>Stop</c>, stepping, or returning to the frame) and should be
/// reclaimed back to XLIDE's WebView2 surface.
/// </summary>
public readonly record struct FocusReclaimSnapshot(
    bool Stopped,
    bool NativeVbeMode,
    bool SurfaceShown,
    bool SurfaceReady,
    bool FrameVisible,
    bool FrameEnabled,
    bool FrameIsForeground,
    bool NativeUnlockActive,
    bool NativeImmediateOpen,
    bool SelectingCallStackFrame,
    bool ProbingCallStack,
    bool ImmediateEvaluating,
    bool CodePanesHeld,
    bool DesignerRunStanding,
    bool InBreak,
    bool InMenuOrMoveSize,
    bool FocusInsideOverlay,
    bool FocusTrappedInFrame,
    nint FocusedWindow,
    long NowMs,
    long LastReclaimAtMs,
    nint LastReclaimedFrom,
    bool ForegroundOnGhostPalette = false
);

/// <summary>
/// Decides when XLIDE should return Win32 keyboard focus to its covering WebView2 surface so
/// keystrokes (<c>F5</c>, <c>F8</c>, typing) never leak to a hidden native <c>VbaWindow</c>
/// underneath the overlay, without disturbing modal dialogs, UserForms, menus, resize drags,
/// Native VBE Mode, or focused controls already inside WebView2.
/// </summary>
public static class FocusReclaimPolicy
{
    /// <summary>
    /// Minimum cooldown before re-attempting focus reclamation against the exact same stolen HWND
    /// if focus has not returned to the overlay in between. Prevents focus ping-pong loops while
    /// still allowing instant reclamation after focus legitimately visits the overlay.
    /// </summary>
    public const long RepeatStolenWindowCooldownMs = 50;

    /// <summary>
    /// Returns true when Win32 keyboard focus is trapped on the covered native frame, one of its
    /// covered child windows, or an off-screen ghosted <c>VBFloatingPalette</c> (for example
    /// Watches activated after confirming Add Watch) and should be moved back to XLIDE's WebView2
    /// surface.
    /// </summary>
    public static bool ShouldReclaim(in FocusReclaimSnapshot state)
    {
        if (state.Stopped || state.NativeVbeMode || !state.SurfaceShown || !state.SurfaceReady)
        {
            return false;
        }

        if (!state.FrameVisible || !state.FrameEnabled)
        {
            return false;
        }

        if (!state.FrameIsForeground && !state.ForegroundOnGhostPalette)
        {
            return false;
        }

        if (state.NativeUnlockActive || state.NativeImmediateOpen)
        {
            return false;
        }

        if (
            state.SelectingCallStackFrame
            || state.ProbingCallStack
            || state.ImmediateEvaluating
            || state.CodePanesHeld
            || (state.DesignerRunStanding && !state.InBreak)
            || state.InMenuOrMoveSize
        )
        {
            return false;
        }

        if (state.FocusInsideOverlay || (!state.FocusTrappedInFrame && !state.ForegroundOnGhostPalette))
        {
            return false;
        }

        if (
            state.LastReclaimAtMs > 0
            && state.FocusedWindow == state.LastReclaimedFrom
            && state.NowMs - state.LastReclaimAtMs < RepeatStolenWindowCooldownMs
        )
        {
            return false;
        }

        return true;
    }
}
