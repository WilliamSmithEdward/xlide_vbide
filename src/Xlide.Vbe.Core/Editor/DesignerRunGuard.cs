using System;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Pure state decisions for keeping VBE7 UserForm Designer COM calls out of active runs.
/// Accessing <c>VBComponent.Designer</c> or hiding <c>DesignerWindow</c> while any VBA project
/// is executing or showing a runtime <c>ThunderDFrame</c> terminates the running UserForm
/// without an error message (#563, #565).
/// </summary>
public static class DesignerRunGuard
{
    /// <summary>
    /// Default launch grace window (in milliseconds) after an execution command starts,
    /// covering the brief interval between posting Run/Step and VBE7 flipping project Mode
    /// or creating the runtime form window.
    /// </summary>
    public const long DefaultLaunchGraceMilliseconds = 1000;

    /// <summary>
    /// Cooldown window (in milliseconds) after a runtime <c>ThunderDFrame</c> UserForm disappears.
    /// For modeless UserForms (<c>Show vbModeless</c>), <c>VBProject.Mode</c> is already Design
    /// when <c>WM_CLOSE</c> destroys the window, and touching <c>VBComponent.Designer</c> while
    /// VBE7 is still finishing form teardown corrupts VBE7's component list (#563, #565).
    /// </summary>
    public const long DefaultFormCloseCooldownMilliseconds = 500;

    /// <summary>
    /// Next lifecycle decision for a native designer window kept visible while a form launched
    /// from the Designer tab via F5 is starting or running.
    /// </summary>
    public enum StandingAction
    {
        /// <summary>The launch is still within its startup grace period; keep the designer standing.</summary>
        WaitForStart,

        /// <summary>Execution or a visible runtime UserForm is active; keep standing and record SawRun.</summary>
        Running,

        /// <summary>The run has finished (or never started before the deadline); put the designer back down.</summary>
        PutBackDown
    }

    /// <summary>
    /// Returns true when background Designer COM probes (such as outside-edit liveness checks,
    /// Properties type-source reads, or markup refreshes) must stand down to avoid terminating
    /// a running UserForm.
    /// </summary>
    public static bool ShouldBlockDesignerAccess(
        bool anyProjectExecuting,
        bool runningFormVisible,
        bool designerRunStanding,
        long nowMs,
        long lastExecutionLaunchMs,
        bool ignoreRecentLaunch = false,
        long launchGraceMs = DefaultLaunchGraceMilliseconds,
        long lastRunningFormSeenMs = 0,
        long formCloseCooldownMs = DefaultFormCloseCooldownMilliseconds
    )
    {
        if (anyProjectExecuting || runningFormVisible || designerRunStanding)
        {
            return true;
        }

        if (ignoreRecentLaunch)
        {
            return false;
        }

        if (lastExecutionLaunchMs > 0)
        {
            var elapsed = nowMs - lastExecutionLaunchMs;

            if (elapsed >= 0 && elapsed < launchGraceMs)
            {
                return true;
            }
        }

        if (lastRunningFormSeenMs > 0)
        {
            var sinceForm = nowMs - lastRunningFormSeenMs;

            if (sinceForm >= 0 && sinceForm < formCloseCooldownMs)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Decides whether the designer window held open for an F5 launch from the Designer tab
    /// must remain standing or can safely be put back down.
    /// </summary>
    public static StandingAction EvaluateDesignerRunStanding(
        bool targetProjectExecuting,
        bool runningFormVisible,
        bool sawRun,
        long nowMs,
        long deadlineMs
    )
    {
        if (targetProjectExecuting || runningFormVisible)
        {
            return StandingAction.Running;
        }

        if (sawRun || nowMs > deadlineMs)
        {
            return StandingAction.PutBackDown;
        }

        return StandingAction.WaitForStart;
    }

    /// <summary>
    /// Returns true when XLIDE may hide a native UserForm designer window and its Toolbox
    /// after touching <c>VBComponent.Designer</c>. Never hides while the developer is working
    /// in native VBE mode (#591), while a run is aimed at that form, or while execution blocks
    /// designer access.
    /// </summary>
    public static bool ShouldKeepDesignerDown(bool nativeVbeMode, bool standingForTarget, bool designerAccessBlocked) =>
        !nativeVbeMode && !standingForTarget && !designerAccessBlocked;

    /// <summary>
    /// Returns true when XLIDE's window hook should automatically suppress the native VBE
    /// Toolbox floating frame. Disabled while the developer is in native VBE mode (#591).
    /// </summary>
    public static bool ShouldSuppressNativeToolbox(bool nativeVbeMode) => !nativeVbeMode;

    /// <summary>
    /// Returns true when an outside-edit fingerprint check may walk open Designer tabs.
    /// Passive <c>SurfaceStirred</c> checks stand down while in native VBE mode so XLIDE does
    /// not walk or close the native UserForm designer the developer is editing (#591); an
    /// explicit <paramref name="forceNow"/> check runs on return to XLIDE or API probe.
    /// </summary>
    public static bool ShouldRunOutsideEditCheck(bool nativeVbeMode, bool forceNow, bool designerAccessBlocked) =>
        !designerAccessBlocked && (!nativeVbeMode || forceNow);

    /// <summary>
    /// Returns true when a COM <c>HRESULT</c> indicates the STA host or VBE7 message filter is
    /// busy, executing code, or disconnected (fail closed for Designer run guards, #632).
    /// Non-busy project errors on unrelated add-in projects should not permanently block
    /// Designer access when the target project is verified in Design Mode.
    /// </summary>
    public static bool IsComBusyHResult(int hr) =>
        hr
            == unchecked((int)0x80010001) // RPC_E_CALL_REJECTED
            || hr
                == unchecked((int)0x8001010A) // RPC_E_SERVERCALL_RETRYLATER
            || hr
                == unchecked((int)0x800AC472) // VBA_E_IGNORE (Excel busy / modal / running)
            || hr
                == unchecked((int)0x80010105) // RPC_E_SERVERFAULT
            || hr == unchecked((int)0x80010108); // RPC_E_DISCONNECTED
}
