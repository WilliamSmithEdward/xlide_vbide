namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// A native VBE <c>ActiveCodePane</c> selection normalized to 1-based UTF-16 character columns.
/// </summary>
public readonly record struct HostCaretLocation(
    string? ProjectId,
    string Module,
    int StartLine,
    int StartColumn,
    int EndLine,
    int EndColumn
)
{
    public bool MatchesModule(string? module, string? projectId)
    {
        if (string.IsNullOrEmpty(module) || !string.Equals(Module, module, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        return ProjectId is null
            || projectId is null
            || string.Equals(ProjectId, projectId, StringComparison.OrdinalIgnoreCase);
    }

    public bool SamePositionAs(HostCaretLocation other) =>
        MatchesModule(other.Module, other.ProjectId)
            && StartLine == other.StartLine
            && StartColumn == other.StartColumn
            && EndLine == other.EndLine
            && EndColumn == other.EndColumn;
}

public enum HostCaretFollowActionKind
{
    None,
    SwitchModule,
    MoveCaret
}

public readonly record struct HostCaretFollowDecision(HostCaretFollowActionKind Kind, HostCaretLocation? Target)
{
    public static HostCaretFollowDecision None => new(HostCaretFollowActionKind.None, null);
}

/// <summary>
/// Decides when XLIDE should follow a host-initiated native VBE <c>ActiveCodePane</c> module or
/// caret move (such as Access "Build Event" / Code Builder, View Code, or external host navigation)
/// without jumping the developer's caret on a plain Alt+Tab round-trip back to XLIDE.
///
/// Key invariants:
/// <list type="bullet">
/// <item>
/// The baseline records where the native VBE caret stood while XLIDE was in charge. Subsequent
/// non-editor foreground transitions (for example Access briefly re-activating <c>OMain</c> 1-2ms
/// before <c>wndclass_desked_gsk</c>, after VBE7 has already moved the caret into an event handler)
/// never overwrite an existing baseline.
/// </item>
/// <item>
/// Coming back to the editor frame or having the host activate a different pane opens a bounded
/// follow window rather than a single 150ms shot, catching slow 20+ control Access forms and
/// Choose Builder / Code Builder insertions that move the VBE caret after the first settle tick.
/// </item>
/// <item>
/// Any developer edit or explicit navigation/caret move in Monaco closes the follow window so a
/// trailing poll never fights the user's cursor.
/// </item>
/// </list>
/// </summary>
public sealed class HostCaretFollowTracker
{
    public const long DefaultFollowWindowMs = 1500;
    private HostCaretLocation? _baseline;
    private bool _leftForHost;
    private bool _allowFirstOpenJump;
    private long _followUntilTickMs;

    public HostCaretLocation? Baseline => _baseline;

    public bool IsFollowing(long nowMs) => _followUntilTickMs > 0 && nowMs < _followUntilTickMs;

    /// <summary>
    /// Updates the known native VBE baseline when XLIDE itself activates a pane, navigates,
    /// restores a breakpoint, or syncs an idle Monaco caret into the active native pane.
    /// </summary>
    public void RecordBaseline(HostCaretLocation? location)
    {
        if (location is { } loc && !EphemeralModules.IsEphemeral(loc.Module))
        {
            _baseline = loc;
        }
    }

    /// <summary>
    /// Called when a non-editor host window (such as Access <c>OMain</c>, Excel <c>XLMAIN</c>, or
    /// the Choose Builder <c>#32770</c> dialog) comes to the foreground. Seeds the baseline only
    /// when none has been recorded yet so intermediate host foreground bounces after VBE7 has
    /// already moved its caret cannot poison the comparison.
    /// </summary>
    public void OnHostWindowCameForward(HostCaretLocation? current)
    {
        if (!_leftForHost && _baseline is null && current is { } loc && !EphemeralModules.IsEphemeral(loc.Module))
        {
            _baseline = loc;
        }

        _leftForHost = true;
        _followUntilTickMs = 0;
        _allowFirstOpenJump = false;
    }

    /// <summary>
    /// Called when the VBE frame window (<c>wndclass_desked_gsk</c>) comes to the foreground.
    /// Opens a bounded follow window so both immediate and delayed host caret moves are caught.
    /// </summary>
    public void OnEditorFrameCameForward(long nowMs, long windowMs = DefaultFollowWindowMs)
    {
        _leftForHost = false;
        var deadline = nowMs + Math.Max(1, windowMs);

        if (deadline > _followUntilTickMs)
        {
            _followUntilTickMs = deadline;
        }
    }

    /// <summary>
    /// Called when the pane tracker detects the host activated a different code pane than the one
    /// currently shown on XLIDE's surface (for example first-open Build Event on a form module).
    /// </summary>
    public void OnHostActivatedDifferentModule(long nowMs, long windowMs = DefaultFollowWindowMs)
    {
        _leftForHost = false;
        _allowFirstOpenJump = true;
        var deadline = nowMs + Math.Max(1, windowMs);

        if (deadline > _followUntilTickMs)
        {
            _followUntilTickMs = deadline;
        }
    }

    /// <summary>
    /// Stops following immediately once the developer interacts with Monaco (typing, clicking a
    /// tab, navigating, or moving the caret after the echo window).
    /// </summary>
    public void CancelFollow()
    {
        _followUntilTickMs = 0;
        _allowFirstOpenJump = false;
    }

    /// <summary>
    /// Pure read-only check for whether the host switched <c>ActiveCodePane</c> to a different
    /// module than the surface is currently showing. Never mutates <see cref="Baseline"/> so a
    /// subsequent <see cref="Evaluate"/> call after adopting module text still observes and emits
    /// the <see cref="HostCaretFollowActionKind.MoveCaret"/> transition (#686).
    /// </summary>
    public HostCaretLocation? PeekModuleSwitch(
        HostCaretLocation? current,
        string? shownModule,
        string? shownProjectId,
        long nowMs
    )
    {
        if (!IsFollowing(nowMs) || current is not { } now || EphemeralModules.IsEphemeral(now.Module))
        {
            return null;
        }

        if (now.MatchesModule(shownModule, shownProjectId))
        {
            return null;
        }

        var hostChangedModule = _baseline is null || !_baseline.Value.MatchesModule(now.Module, now.ProjectId);
        return hostChangedModule ? now : null;
    }

    /// <summary>
    /// Evaluates the current native <c>ActiveCodePane</c> selection against the tracked baseline
    /// and surface state during an active follow window.
    /// </summary>
    public HostCaretFollowDecision Evaluate(
        HostCaretLocation? current,
        string? shownModule,
        string? shownProjectId,
        bool showingNonCodeTab,
        bool hasUnwritten,
        long nowMs
    )
    {
        if (!IsFollowing(nowMs))
        {
            _followUntilTickMs = 0;
            _allowFirstOpenJump = false;
            return HostCaretFollowDecision.None;
        }

        if (current is not { } now || EphemeralModules.IsEphemeral(now.Module))
        {
            return HostCaretFollowDecision.None;
        }

        if (!now.MatchesModule(shownModule, shownProjectId))
        {
            // Host moved ActiveCodePane to a different module than the surface is showing.
            // Switch when the baseline was on another module (or absent) so a host-driven Build
            // Event / View Code opens the target module even if a WinEvent was missed or delayed.
            var hostChangedModule = _baseline is null || !_baseline.Value.MatchesModule(now.Module, now.ProjectId);

            if (hostChangedModule)
            {
                _allowFirstOpenJump = true;
                return new HostCaretFollowDecision(HostCaretFollowActionKind.SwitchModule, now);
            }

            return HostCaretFollowDecision.None;
        }

        if (hasUnwritten)
        {
            return HostCaretFollowDecision.None;
        }

        var moved = _baseline is { } previous
            ? !previous.SamePositionAs(now)
            : _allowFirstOpenJump
                || now.StartLine > 1
                || now.StartColumn > 1
                || now.EndLine != now.StartLine
                || now.EndColumn != now.StartColumn;

        if (moved)
        {
            _baseline = now;
            _allowFirstOpenJump = false;
            return new HostCaretFollowDecision(HostCaretFollowActionKind.MoveCaret, now);
        }

        if (_baseline is null)
        {
            _baseline = now;
        }

        // If the surface is sitting on a Designer/History/PQ tab while the host pointed at the
        // same module and line as before (e.g. clicking Build Event on the same button while a
        // non-code tab is open), do not steal the tab unless the host actually moved the caret.
        _ = showingNonCodeTab;
        return HostCaretFollowDecision.None;
    }
}
