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

/// <summary>Outcome of evaluating a <see cref="FocusReclaimSnapshot"/>.</summary>
public enum FocusReclaimDecision
{
    /// <summary>Do not touch Win32 focus right now.</summary>
    None,

    /// <summary>Move Win32 focus back to XLIDE's covering WebView2 surface immediately.</summary>
    ReclaimNow,

    /// <summary>
    /// All eligibility checks passed, but the per-window cooldown is active; schedule a single
    /// bounded retry after the remaining cooldown elapses so a back-to-back native focus steal
    /// cannot leave focus stranded on the covered pane.
    /// </summary>
    RetryAfterCooldown
}

/// <summary>
/// Decides when XLIDE should return Win32 keyboard focus to its covering WebView2 surface so
/// keystrokes (<c>F5</c>, <c>F8</c>, <c>Ctrl+F</c>, typing) never leak to a hidden native
/// <c>VbaWindow</c> underneath the overlay, without disturbing modal dialogs, UserForms, menus,
/// resize drags, Native VBE Mode, or focused controls already inside WebView2.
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
    /// Maximum bounded post-cooldown retries against the exact same stolen HWND without an
    /// intervening overlay focus confirmation. Closes the deferred-MDI double-steal gap while
    /// guaranteeing reclamation can never spin if WebView2 refuses focus.
    /// </summary>
    public const int MaxConsecutiveSameWindowRetries = 2;

    /// <summary>
    /// Returns true when Win32 keyboard focus is trapped on the covered native frame, one of its
    /// covered child windows, or an off-screen ghosted <c>VBFloatingPalette</c> (for example
    /// Watches activated after confirming Add Watch) and should be moved back to XLIDE's WebView2
    /// surface immediately.
    /// </summary>
    public static bool ShouldReclaim(in FocusReclaimSnapshot state) =>
        Evaluate(in state, consecutiveSameWindowRetries: 0, out _) == FocusReclaimDecision.ReclaimNow;

    /// <summary>
    /// Evaluates <paramref name="state"/> and distinguishes ineligible states
    /// (<see cref="FocusReclaimDecision.None"/>), immediate reclamation
    /// (<see cref="FocusReclaimDecision.ReclaimNow"/>), and cooldown-deferred retries
    /// (<see cref="FocusReclaimDecision.RetryAfterCooldown"/>).
    /// </summary>
    public static FocusReclaimDecision Evaluate(
        in FocusReclaimSnapshot state,
        int consecutiveSameWindowRetries,
        out long retryDelayMs
    )
    {
        retryDelayMs = 0;

        if (state.Stopped || state.NativeVbeMode || !state.SurfaceShown || !state.SurfaceReady)
        {
            return FocusReclaimDecision.None;
        }

        if (!state.FrameVisible || !state.FrameEnabled)
        {
            return FocusReclaimDecision.None;
        }

        if (!state.FrameIsForeground && !state.ForegroundOnGhostPalette)
        {
            return FocusReclaimDecision.None;
        }

        if (state.NativeUnlockActive || state.NativeImmediateOpen)
        {
            return FocusReclaimDecision.None;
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
            return FocusReclaimDecision.None;
        }

        if (state.FocusInsideOverlay || (!state.FocusTrappedInFrame && !state.ForegroundOnGhostPalette))
        {
            return FocusReclaimDecision.None;
        }

        if (
            state.LastReclaimAtMs > 0
            && state.FocusedWindow == state.LastReclaimedFrom
            && state.NowMs - state.LastReclaimAtMs < RepeatStolenWindowCooldownMs
        )
        {
            if (consecutiveSameWindowRetries < MaxConsecutiveSameWindowRetries)
            {
                var elapsed = Math.Max(0, state.NowMs - state.LastReclaimAtMs);
                retryDelayMs = Math.Clamp(RepeatStolenWindowCooldownMs - elapsed, 1, RepeatStolenWindowCooldownMs);
                return FocusReclaimDecision.RetryAfterCooldown;
            }

            return FocusReclaimDecision.None;
        }

        return FocusReclaimDecision.ReclaimNow;
    }
}
