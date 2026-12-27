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
        long launchGraceMs = DefaultLaunchGraceMilliseconds
    )
    {
        if (anyProjectExecuting || runningFormVisible || designerRunStanding)
        {
            return true;
        }

        if (ignoreRecentLaunch || lastExecutionLaunchMs <= 0)
        {
            return false;
        }

        var elapsed = nowMs - lastExecutionLaunchMs;
        return elapsed >= 0 && elapsed < launchGraceMs;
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
}
