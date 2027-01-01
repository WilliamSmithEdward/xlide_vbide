namespace Xlide.Vbe.Core.Editor;

/// <summary>One module tab waiting for a workbook's interactive Save As dialog to finish (#670).</summary>
public sealed record PendingSaveAsCloseTarget(string Component, string? ProjectDisplay);

/// <summary>
/// Tracks an in-flight Confirm-Close "Save" on a never-saved (<c>Path == ""</c>) or read-only
/// (<c>ReadOnly == true</c>) document that delegated to the host's native Save As dialog, closing
/// all requested module tabs only if Save As completes with a writable saved disk path (#670).
/// </summary>
public sealed record PendingSaveAsClose(
    string? ProjectId,
    string Display,
    IReadOnlyList<PendingSaveAsCloseTarget> Targets,
    long StartedAtMs,
    bool SawSaveAsDialog = false,
    long DialogDismissedAtMs = 0
)
{
    public string Component => Targets[0].Component;
    public string? ProjectDisplay => Targets[0].ProjectDisplay;
}

public enum PendingSaveAsCloseAction
{
    None,
    CompleteAndClose,
    Cancelled
}

/// <summary>
/// Pure state machine governing <see cref="PendingSaveAsClose"/> lifecycle:
/// completes when the document gains a writable saved path and reads clean with no unwritten edits,
/// batches sibling Close-All tabs from the same workbook under one Save As dialog, cancels cleanly
/// shortly after Save As closes without saving or when an explicit command is issued while still
/// unsaved/read-only, and falls back to a timeout if no dialog is ever seen.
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
        Current = new PendingSaveAsClose(
            projectId,
            display,
            [new PendingSaveAsCloseTarget(component, projectDisplay)],
            nowMs
        );

    /// <summary>
    /// Attaches a sibling tab from the same workbook (e.g. from Close All / Close Others) to the
    /// active Save As close request so a second Confirm-Close modal does not pop over Save As.
    /// </summary>
    public bool AddTarget(string display, string component, string? projectDisplay)
    {
        if (Current is not { } pending || !string.Equals(pending.Display, display, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        if (pending.Targets.Any(t => string.Equals(t.Component, component, StringComparison.OrdinalIgnoreCase)))
        {
            return true;
        }

        Current = pending with
        {
            Targets =
            [
                .. pending.Targets,
                new PendingSaveAsCloseTarget(component, projectDisplay)
            ]
        };
        return true;
    }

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
            var renamedTargets = pending.Targets
                .Select(t => string.IsNullOrEmpty(t.ProjectDisplay) ? t : t with { ProjectDisplay = newDisplay })
                .ToArray();

            Current = pending with
            {
                ProjectId = newId,
                Display = newDisplay,
                Targets = renamedTargets
            };
        }
    }

    public void AdoptComponentRename(string? display, string oldComponent, string newComponent)
    {
        if (
            Current is not { } pending
            || string.IsNullOrEmpty(display)
            || !string.Equals(pending.Display, display, StringComparison.OrdinalIgnoreCase)
        )
        {
            return;
        }

        var changed = false;
        var updated = new PendingSaveAsCloseTarget[pending.Targets.Count];

        for (var i = 0; i < pending.Targets.Count; i++)
        {
            var target = pending.Targets[i];

            if (string.Equals(target.Component, oldComponent, StringComparison.OrdinalIgnoreCase))
            {
                updated[i] = target with { Component = newComponent };
                changed = true;
            }

            else
            {
                updated[i] = target;
            }
        }

        if (changed)
        {
            Current = pending with { Targets = updated };
        }
    }

    /// <summary>
    /// Cancels a pending Save As close when the user begins another explicit action while the
    /// document still has no writable saved path, so a later independent Ctrl+S never auto-closes
    /// the tab.
    /// </summary>
    public bool CancelIfUnsaved(bool hasWritableSavedPath)
    {
        if (Current is null || hasWritableSavedPath)
        {
            return false;
        }

        Current = null;
        return true;
    }

    public PendingSaveAsCloseAction Poll(
        bool projectExists,
        bool hasWritableSavedPath,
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

        if (hasWritableSavedPath && workbookSaved == true && !hasUnwritten)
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
