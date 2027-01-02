namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Pure snapshot evaluated by <see cref="CoveredNativeKeyPolicy"/> when a <c>WM_KEYDOWN</c> message
/// is dequeued on the VBE UI thread while XLIDE is covering the native canvas (#687).
/// </summary>
public readonly record struct CoveredNativeKeySnapshot(
    bool Stopped,
    bool NativeVbeMode,
    bool SurfaceShown,
    bool SurfaceReady,
    bool FrameVisible,
    bool FrameEnabled,
    bool NativeUnlockActive,
    bool NativeImmediateOpen,
    bool SelectingCallStackFrame,
    bool ProbingCallStack,
    bool ImmediateEvaluating,
    bool CodePanesHeld,
    bool DesignerRunStanding,
    bool InBreak,
    bool InMenuOrMoveSize,
    bool TargetInsideOverlay,
    bool TargetTrappedInFrame,
    bool TargetOnGhostPalette,
    bool HotkeyRecording,
    uint VirtualKey,
    bool Control,
    bool Shift,
    bool Alt,
    bool IsRepeat
);

/// <summary>Action to take for a <c>WM_KEYDOWN</c> dequeued on a covered native VBE window.</summary>
public enum CoveredNativeKeyAction
{
    /// <summary>Leave the Win32 message untouched so VBE7 / Windows / WebView2 processes it normally.</summary>
    PassThrough,

    /// <summary>
    /// Neutralize the native <c>WM_KEYDOWN</c> (preventing broken native dialogs or silent edits
    /// to a covered <c>VbaWindow</c>) and schedule focus reclamation back to XLIDE's surface.
    /// </summary>
    SwallowAndReclaimOnly,

    /// <summary>
    /// Neutralize the native <c>WM_KEYDOWN</c>, reclaim focus back to XLIDE's surface, and invoke
    /// <see cref="CoveredNativeKeyDecision.SurfaceCommand"/> on the editor surface.
    /// </summary>
    RedirectSurfaceCommand,

    /// <summary>
    /// Neutralize the native <c>WM_KEYDOWN</c>, reclaim focus back to XLIDE's surface, and invoke
    /// <see cref="CoveredNativeKeyDecision.HostCommand"/> through the session command pipeline.
    /// </summary>
    RedirectHostCommand
}

/// <summary>Decision returned by <see cref="CoveredNativeKeyPolicy.Evaluate"/>.</summary>
public readonly record struct CoveredNativeKeyDecision(
    CoveredNativeKeyAction Action,
    string? SurfaceCommand = null,
    int HostCommand = 0
)
{
    public static readonly CoveredNativeKeyDecision Pass = new(CoveredNativeKeyAction.PassThrough);
    public static readonly CoveredNativeKeyDecision SwallowOnly = new(CoveredNativeKeyAction.SwallowAndReclaimOnly);
}

/// <summary>
/// Closes the narrow race window between a VBE7 native focus steal (for example right after
/// opening/re-showing VBE or activating a native code pane) and XLIDE's queued focus reclaim pass.
/// When a <c>WM_KEYDOWN</c> lands on the covered native VBE frame, a covered native child window
/// (<c>VbaWindow</c>, <c>MDIClient</c>), or an off-screen ghost palette, this policy blocks VBE7's
/// native Find/Replace dialogs and covered-pane accelerators and routes them cleanly to XLIDE
/// without disturbing modal dialogs, UserForms, <c>Alt</c> chords, <c>Ctrl+Break</c>, menus,
/// Native VBE Mode, or focused WebView2 controls (#687).
/// </summary>
public static class CoveredNativeKeyPolicy
{
    private const uint VkCancel = 0x03; // Ctrl+Break
    private const uint VkShift = 0x10;
    private const uint VkControl = 0x11;
    private const uint VkMenu = 0x12; // Alt
    private const uint VkPause = 0x13;
    private const uint VkCapital = 0x14;
    private const uint VkEscape = 0x1B;
    private const uint VkInsert = 0x2D;
    private const uint VkDelete = 0x2E;
    private const uint VkA = 0x41;
    private const uint VkC = 0x43;
    private const uint VkF = 0x46;
    private const uint VkH = 0x48;
    private const uint VkK = 0x4B;
    private const uint VkV = 0x56;
    private const uint VkX = 0x58;
    private const uint VkY = 0x59;
    private const uint VkZ = 0x5A;
    private const uint VkLWin = 0x5B;
    private const uint VkRWin = 0x5C;
    private const uint VkF3 = 0x72;
    private const uint VkNumLock = 0x90;
    private const uint VkScroll = 0x91;
    private const uint VkLShift = 0xA0;
    private const uint VkRShift = 0xA1;
    private const uint VkLControl = 0xA2;
    private const uint VkRControl = 0xA3;
    private const uint VkLMenu = 0xA4;
    private const uint VkRMenu = 0xA5;

    /// <summary>
    /// Resolves the surface command corresponding to an editor search/undo shortcut that VBE7
    /// otherwise handles natively on a covered <c>VbaWindow</c>, or null if none applies.
    /// </summary>
    public static string? CoveredEditorCommandForKey(uint virtualKey, bool shift, bool control) => (
        virtualKey,
        shift,
        control
    ) switch
    {
        (VkF, false, true) => "xlide.search.open",
        (VkH, false, true) => "xlide.search.replace",
        (VkF, true, true) => "xlide.search.project",
        (VkZ, false, true) => "undo",
        (VkY, false, true) => "redo",
        _ => null
    };

    /// <summary>
    /// Evaluates whether a <c>WM_KEYDOWN</c> message dequeued on the VBE UI thread should pass
    /// through untouched, be swallowed while reclaiming focus, or be redirected to an XLIDE
    /// surface/host command.
    /// </summary>
    public static CoveredNativeKeyDecision Evaluate(
        in CoveredNativeKeySnapshot state,
        string? mappedSurfaceCommand = null,
        int mappedHostCommand = 0,
        bool isRemappedOrClaimed = false
    )
    {
        if (state.Stopped || state.NativeVbeMode || !state.SurfaceShown || !state.SurfaceReady)
        {
            return CoveredNativeKeyDecision.Pass;
        }

        // FrameVisible && FrameEnabled plus TargetTrappedInFrame / TargetOnGhostPalette already
        // prove this WM_KEYDOWN is addressed directly to a covered native VBE window (not Excel
        // EXCEL7, not a #32770 modal, not a UserForm, not Object Browser, and not WebView2).
        // Deliberately do NOT gate on GetForegroundWindow() == frame so fast Ctrl+F/Ctrl+H presses
        // during Alt+F11 / window-activation transitions cannot slip past the guard (#687).
        if (!state.FrameVisible || !state.FrameEnabled)
        {
            return CoveredNativeKeyDecision.Pass;
        }

        if (
            state.NativeUnlockActive
            || state.NativeImmediateOpen
            || state.SelectingCallStackFrame
            || state.ProbingCallStack
            || state.ImmediateEvaluating
            || state.CodePanesHeld
            || (state.DesignerRunStanding && !state.InBreak)
            || state.InMenuOrMoveSize
        )
        {
            return CoveredNativeKeyDecision.Pass;
        }

        if (state.TargetInsideOverlay || (!state.TargetTrappedInFrame && !state.TargetOnGhostPalette))
        {
            return CoveredNativeKeyDecision.Pass;
        }

        // Never intercept Alt chords (Alt+F11, Alt+F4, Alt+Space, Alt+Tab, AltGr), Ctrl+Break,
        // Escape, or bare modifier/lock keys.
        if (state.Alt || IsAlwaysPassThroughKey(state.VirtualKey))
        {
            return CoveredNativeKeyDecision.Pass;
        }

        var surfaceCommand = mappedSurfaceCommand
            ?? CoveredEditorCommandForKey(state.VirtualKey, state.Shift, state.Control);

        if (surfaceCommand is not null)
        {
            if (state.HotkeyRecording || state.IsRepeat || isRemappedOrClaimed)
            {
                return CoveredNativeKeyDecision.SwallowOnly;
            }

            return new CoveredNativeKeyDecision(
                CoveredNativeKeyAction.RedirectSurfaceCommand,
                SurfaceCommand: surfaceCommand
            );
        }

        if (mappedHostCommand != 0)
        {
            if (state.HotkeyRecording || state.IsRepeat || isRemappedOrClaimed)
            {
                return CoveredNativeKeyDecision.SwallowOnly;
            }

            return new CoveredNativeKeyDecision(
                CoveredNativeKeyAction.RedirectHostCommand,
                HostCommand: mappedHostCommand
            );
        }

        if (IsSwallowOnlyNativeChord(state.VirtualKey, state.Shift, state.Control))
        {
            return CoveredNativeKeyDecision.SwallowOnly;
        }

        return CoveredNativeKeyDecision.Pass;
    }

    private static bool IsAlwaysPassThroughKey(uint vk) =>
        vk is VkCancel
            or VkPause
            or VkEscape
            or VkShift
            or VkControl
            or VkMenu
            or VkLShift
            or VkRShift
            or VkLControl
            or VkRControl
            or VkLMenu
            or VkRMenu
            or VkLWin
            or VkRWin
            or VkCapital
            or VkNumLock
            or VkScroll;

    /// <summary>
    /// Native VBE7 shortcuts that either pop up native Find (F3 with an empty search buffer) or
    /// silently mutate/copy from the hidden native <c>CodeModule</c> behind Monaco's back.
    /// </summary>
    private static bool IsSwallowOnlyNativeChord(uint vk, bool shift, bool control) => vk switch
    {
        // F3 / Shift+F3 / Ctrl+F3 / Ctrl+Shift+F3: native Find Next/Prev (opens native Find if empty).
        VkF3 => true,
        // Clipboard / select-all / quick-cut chords on a covered VbaWindow must never mutate
        // the hidden native CodeModule or overwrite the clipboard with hidden-pane text.
        VkX or VkV or VkC or VkA or VkK when control && !shift => true,
        VkDelete or VkInsert when shift && !control => true,
        _ => false
    };
}
