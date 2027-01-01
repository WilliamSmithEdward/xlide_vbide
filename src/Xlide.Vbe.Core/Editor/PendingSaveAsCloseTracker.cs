namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Tracks an in-flight Confirm-Close "Save" on a never-saved document (<c>Path == ""</c>) that
/// delegated to the host's native Save As dialog, closing the requested module tab only if Save As
/// completes with a saved disk path (#670).
/// </summary>
public sealed record PendingSaveAsClose(
    string? ProjectId,
    string Display,
    string Component,
    string? ProjectDisplay,
    long StartedAtMs,
    bool SawSaveAsDialog = false,
    long DialogDismissedAtMs = 0
);

public enum PendingSaveAsCloseAction
{
    None,
    CompleteAndClose,
    Cancelled
}

/// <summary>
/// Pure state machine governing <see cref="PendingSaveAsClose"/> lifecycle:
/// completes when the document gains a saved path and reads clean with no unwritten edits,
/// cancels cleanly shortly after the Save As dialog closes without saving or when an explicit
/// command is issued while still unsaved, and falls back to a timeout if no dialog is ever seen.
/// </summary>
public sealed class PendingSaveAsCloseTracker
{
    public const long DefaultDialogDismissGraceMilliseconds = 1_500;
    public const long DefaultMaxWaitMilliseconds = 120_000;
    private readonly long _dismissGraceMs;
    private readonly long _maxWaitMs;

    public PendingSaveAsCloseTracker(
        long dialogDismissGraceMilliseconds = DefaultDialogDismissGraceMilliseconds,
        long maxWaitMilliseconds = DefaultMaxWaitMilliseconds
    )
    {
        _dismissGraceMs = Math.Max(0, dialogDismissGraceMilliseconds);
        _maxWaitMs = Math.Max(0, maxWaitMilliseconds);
    }

    public PendingSaveAsClose? Current { get; private set; }

    public void Start(string? projectId, string display, string component, string? projectDisplay, long nowMs) =>
        Current = new PendingSaveAsClose(projectId, display, component, projectDisplay, nowMs);

    public void Clear() => Current = null;

    public void AdoptRename(string oldId, string oldDisplay, string newId, string newDisplay)
    {
        if (Current is not { } pending)
        {
            return;
        }

        if (
            (pending.ProjectId is not null
                && string.Equals(pending.ProjectId, oldId, StringComparison.OrdinalIgnoreCase))
            || string.Equals(pending.Display, oldDisplay, StringComparison.OrdinalIgnoreCase)
        )
        {
            Current = pending with
            {
                ProjectId = newId,
                Display = newDisplay,
                ProjectDisplay = string.IsNullOrEmpty(pending.ProjectDisplay) ? pending.ProjectDisplay : newDisplay
            };
        }
    }

    /// <summary>
    /// Cancels a pending Save As close when the user begins another explicit action while the
    /// document still has no saved path, so a later independent Ctrl+S never auto-closes the tab.
    /// </summary>
    public bool CancelIfUnsaved(bool hasSavedPath)
    {
        if (Current is null || hasSavedPath)
        {
            return false;
        }

        Current = null;
        return true;
    }

    public PendingSaveAsCloseAction Poll(
        bool projectExists,
        bool hasSavedPath,
        bool? workbookSaved,
        bool hasUnwritten,
        bool hasStandingDialogs,
        long nowMs,
        out PendingSaveAsClose? completed
    )
    {
        completed = null;

        if (Current is not { } pending)
        {
            return PendingSaveAsCloseAction.None;
        }

        if (!projectExists)
        {
            Current = null;
            return PendingSaveAsCloseAction.Cancelled;
        }

        if (hasSavedPath && workbookSaved == true && !hasUnwritten)
        {
            completed = pending;
            Current = null;
            return PendingSaveAsCloseAction.CompleteAndClose;
        }

        if (hasStandingDialogs)
        {
            if (!pending.SawSaveAsDialog || pending.DialogDismissedAtMs != 0)
            {
                Current = pending with
                {
                    SawSaveAsDialog = true,
                    DialogDismissedAtMs = 0
                };
            }

            return PendingSaveAsCloseAction.None;
        }

        if (pending.SawSaveAsDialog)
        {
            if (pending.DialogDismissedAtMs == 0)
            {
                Current = pending with { DialogDismissedAtMs = nowMs };
                return PendingSaveAsCloseAction.None;
            }

            if (nowMs - pending.DialogDismissedAtMs > _dismissGraceMs)
            {
                Current = null;
                return PendingSaveAsCloseAction.Cancelled;
            }

            return PendingSaveAsCloseAction.None;
        }

        if (nowMs - pending.StartedAtMs > _maxWaitMs)
        {
            Current = null;
            return PendingSaveAsCloseAction.Cancelled;
        }

        return PendingSaveAsCloseAction.None;
    }
}
