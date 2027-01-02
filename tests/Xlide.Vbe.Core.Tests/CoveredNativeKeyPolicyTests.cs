using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class CoveredNativeKeyPolicyTests
{
    private const uint VkCancel = 0x03;
    private const uint VkShift = 0x10;
    private const uint VkControl = 0x11;
    private const uint VkMenu = 0x12;
    private const uint VkPause = 0x13;
    private const uint VkEscape = 0x1B;
    private const uint VkInsert = 0x2D;
    private const uint VkDelete = 0x2E;
    private const uint VkA = 0x41;
    private const uint VkC = 0x43;
    private const uint VkF = 0x46;
    private const uint VkG = 0x47;
    private const uint VkH = 0x48;
    private const uint VkK = 0x4B;
    private const uint VkS = 0x53;
    private const uint VkV = 0x56;
    private const uint VkX = 0x58;
    private const uint VkY = 0x59;
    private const uint VkZ = 0x5A;
    private const uint VkF3 = 0x72;
    private const uint VkF4 = 0x73;
    private const uint VkF5 = 0x74;
    private const uint VkF11 = 0x7A;

    private static CoveredNativeKeySnapshot BaselineCovered(
        uint vk = VkF,
        bool control = true,
        bool shift = false,
        bool alt = false,
        bool isRepeat = false
    ) =>
        new(
            Stopped: false,
            NativeVbeMode: false,
            SurfaceShown: true,
            SurfaceReady: true,
            FrameVisible: true,
            FrameEnabled: true,
            NativeUnlockActive: false,
            NativeImmediateOpen: false,
            SelectingCallStackFrame: false,
            ProbingCallStack: false,
            ImmediateEvaluating: false,
            CodePanesHeld: false,
            DesignerRunStanding: false,
            InBreak: false,
            InMenuOrMoveSize: false,
            TargetInsideOverlay: false,
            TargetTrappedInFrame: true,
            TargetOnGhostPalette: false,
            HotkeyRecording: false,
            VirtualKey: vk,
            Control: control,
            Shift: shift,
            Alt: alt,
            IsRepeat: isRepeat
        );

    [Fact]
    public void RedirectsCtrlFAndCtrlHAndCtrlShiftFAndUndoRedoToXlideSurface()
    {
        var find = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkF, control: true, shift: false));
        Assert.Equal(CoveredNativeKeyAction.RedirectSurfaceCommand, find.Action);
        Assert.Equal("xlide.search.open", find.SurfaceCommand);

        var replace = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkH, control: true, shift: false));
        Assert.Equal(CoveredNativeKeyAction.RedirectSurfaceCommand, replace.Action);
        Assert.Equal("xlide.search.replace", replace.SurfaceCommand);

        var findProject = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkF, control: true, shift: true));
        Assert.Equal(CoveredNativeKeyAction.RedirectSurfaceCommand, findProject.Action);
        Assert.Equal("xlide.search.project", findProject.SurfaceCommand);

        var undo = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkZ, control: true, shift: false));
        Assert.Equal(CoveredNativeKeyAction.RedirectSurfaceCommand, undo.Action);
        Assert.Equal("undo", undo.SurfaceCommand);

        var redo = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkY, control: true, shift: false));
        Assert.Equal(CoveredNativeKeyAction.RedirectSurfaceCommand, redo.Action);
        Assert.Equal("redo", redo.SurfaceCommand);
    }

    [Fact]
    public void RedirectsMappedSurfaceAndHostCommandsWhenTrappedOnCoveredWindow()
    {
        var imm = CoveredNativeKeyPolicy.Evaluate(
            BaselineCovered(VkG, control: true),
            mappedSurfaceCommand: "xlide.panel.immediate"
        );
        Assert.Equal(CoveredNativeKeyAction.RedirectSurfaceCommand, imm.Action);
        Assert.Equal("xlide.panel.immediate", imm.SurfaceCommand);

        var run = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkF5, control: false), mappedHostCommand: 186);
        Assert.Equal(CoveredNativeKeyAction.RedirectHostCommand, run.Action);
        Assert.Equal(186, run.HostCommand);

        var save = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkS, control: true), mappedHostCommand: 3);
        Assert.Equal(CoveredNativeKeyAction.RedirectHostCommand, save.Action);
        Assert.Equal(3, save.HostCommand);
    }

    [Fact]
    public void SwallowsNativeF3AndDestructiveCoveredEditChordsWithoutOpeningNativeFindOrMutatingCode()
    {
        foreach (var (vk, ctrl, shift) in new[]
        {
            (VkF3, false, false),
            (VkF3, false, true),
            (VkF3, true, false),
            (VkF3, true, true),
            (VkX, true, false),
            (VkV, true, false),
            (VkC, true, false),
            (VkA, true, false),
            (VkK, true, false),
            (VkDelete, false, true),
            (VkInsert, false, true)
        })
        {
            var res = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(vk, control: ctrl, shift: shift));
            Assert.Equal(CoveredNativeKeyAction.SwallowAndReclaimOnly, res.Action);
        }
    }

    [Fact]
    public void SwallowsWithoutDispatchingOnRepeatRemapOrHotkeyRecording()
    {
        var repeat = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkF, control: true, isRepeat: true));
        Assert.Equal(CoveredNativeKeyAction.SwallowAndReclaimOnly, repeat.Action);

        var remapped = CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkF, control: true), isRemappedOrClaimed: true);
        Assert.Equal(CoveredNativeKeyAction.SwallowAndReclaimOnly, remapped.Action);

        var recording = CoveredNativeKeyPolicy.Evaluate(
            BaselineCovered(VkH, control: true) with { HotkeyRecording = true }
        );
        Assert.Equal(CoveredNativeKeyAction.SwallowAndReclaimOnly, recording.Action);
    }

    [Fact]
    public void AlwaysPassesThroughForOverlayModalsNativeModesUserFormsAltChordsAndCtrlBreak()
    {
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { TargetInsideOverlay = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { FrameEnabled = false }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { FrameVisible = false }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { Stopped = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { NativeVbeMode = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { SurfaceShown = false }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { SurfaceReady = false }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { NativeUnlockActive = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { NativeImmediateOpen = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { SelectingCallStackFrame = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { ProbingCallStack = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { ImmediateEvaluating = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { CodePanesHeld = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered() with { InMenuOrMoveSize = true }).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(
                BaselineCovered() with
                {
                    DesignerRunStanding = true,
                    InBreak = false
                }
            ).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(
                BaselineCovered() with
                {
                    TargetTrappedInFrame = false,
                    TargetOnGhostPalette = false
                }
            ).Action
        );

        // Alt+F11, Alt+F4, AltGr (Ctrl+Alt+F), Ctrl+Break, Escape, and bare modifiers must always pass through.
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkF11, control: false, alt: true)).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkF4, control: false, alt: true)).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkF, control: true, alt: true)).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkCancel, control: true)).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkPause, control: true)).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkEscape, control: false)).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkControl, control: true)).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkShift, control: false, shift: true)).Action
        );
        Assert.Equal(
            CoveredNativeKeyAction.PassThrough,
            CoveredNativeKeyPolicy.Evaluate(BaselineCovered(VkMenu, control: false, alt: true)).Action
        );

        // While broken inside a UserForm launch, covered Ctrl+F still redirects to XLIDE Find.
        var designerBreak = CoveredNativeKeyPolicy.Evaluate(
            BaselineCovered() with
            {
                DesignerRunStanding = true,
                InBreak = true
            }
        );
        Assert.Equal(CoveredNativeKeyAction.RedirectSurfaceCommand, designerBreak.Action);

        // Off-screen ghost palette target also redirects Ctrl+F cleanly.
        var ghostPalette = CoveredNativeKeyPolicy.Evaluate(
            BaselineCovered() with
            {
                TargetTrappedInFrame = false,
                TargetOnGhostPalette = true
            }
        );
        Assert.Equal(CoveredNativeKeyAction.RedirectSurfaceCommand, ghostPalette.Action);
    }

    [Fact]
    public void RandomizedKeyAndStateFuzzEnforcesEverySafetyInvariant()
    {
        var rng = new Random(687999);

        for (var i = 0; i < 10_000; i++)
        {
            var vk = (uint)rng.Next(0, 256);
            var ctrl = rng.Next(2) == 0;
            var shift = rng.Next(2) == 0;
            var alt = rng.Next(4) == 0;
            var repeat = rng.Next(3) == 0;
            var remapped = rng.Next(5) == 0;
            var mappedSurface = rng.Next(8) == 0 ? "xlide.panel.immediate" : null;
            var mappedHost = mappedSurface is null && rng.Next(8) == 0 ? 186 : 0;

            var state = new CoveredNativeKeySnapshot(
                Stopped: rng.Next(12) == 0,
                NativeVbeMode: rng.Next(12) == 0,
                SurfaceShown: rng.Next(12) != 0,
                SurfaceReady: rng.Next(12) != 0,
                FrameVisible: rng.Next(12) != 0,
                FrameEnabled: rng.Next(12) != 0,
                NativeUnlockActive: rng.Next(15) == 0,
                NativeImmediateOpen: rng.Next(15) == 0,
                SelectingCallStackFrame: rng.Next(15) == 0,
                ProbingCallStack: rng.Next(15) == 0,
                ImmediateEvaluating: rng.Next(15) == 0,
                CodePanesHeld: rng.Next(15) == 0,
                DesignerRunStanding: rng.Next(10) == 0,
                InBreak: rng.Next(2) == 0,
                InMenuOrMoveSize: rng.Next(15) == 0,
                TargetInsideOverlay: rng.Next(5) == 0,
                TargetTrappedInFrame: rng.Next(3) != 0,
                TargetOnGhostPalette: rng.Next(6) == 0,
                HotkeyRecording: rng.Next(10) == 0,
                VirtualKey: vk,
                Control: ctrl,
                Shift: shift,
                Alt: alt,
                IsRepeat: repeat
            );

            var decision = CoveredNativeKeyPolicy.Evaluate(in state, mappedSurface, mappedHost, remapped);

            // Safety invariants that must NEVER be violated under any randomized state:
            if (
                state.Stopped
                || state.NativeVbeMode
                || !state.SurfaceShown
                || !state.SurfaceReady
                || !state.FrameVisible
                || !state.FrameEnabled
                || state.TargetInsideOverlay
                || (!state.TargetTrappedInFrame && !state.TargetOnGhostPalette)
                || state.Alt
                || (state.DesignerRunStanding && !state.InBreak)
                || state.InMenuOrMoveSize
                || vk is VkCancel or VkPause or VkEscape or VkShift or VkControl or VkMenu
            )
            {
                Assert.Equal(CoveredNativeKeyAction.PassThrough, decision.Action);
            }

            if (decision.Action == CoveredNativeKeyAction.RedirectSurfaceCommand)
            {
                Assert.False(string.IsNullOrEmpty(decision.SurfaceCommand));
                Assert.Equal(0, decision.HostCommand);
                Assert.False(state.IsRepeat || state.HotkeyRecording || remapped);
            }

            else if (decision.Action == CoveredNativeKeyAction.RedirectHostCommand)
            {
                Assert.NotEqual(0, decision.HostCommand);
                Assert.Null(decision.SurfaceCommand);
                Assert.False(state.IsRepeat || state.HotkeyRecording || remapped);
            }
        }
    }
}
