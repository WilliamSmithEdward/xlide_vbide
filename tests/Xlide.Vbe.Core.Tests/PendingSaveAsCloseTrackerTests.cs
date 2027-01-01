using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class PendingSaveAsCloseTrackerTests
{
    [Fact]
    public void CompletesAndClosesWhenSaveAsProducesSavedPathAndCleanWorkbook()
    {
        var tracker = new PendingSaveAsCloseTracker();
        tracker.Start("Book1", "Book1", "ThisWorkbook", "Book1", nowMs: 1_000);

        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(
                projectExists: true,
                hasSavedPath: false,
                workbookSaved: false,
                hasUnwritten: false,
                hasStandingDialogs: true,
                nowMs: 1_200,
                out _
            )
        );
        Assert.True(tracker.Current?.SawSaveAsDialog);

        tracker.AdoptRename("Book1", "Book1", @"C:\Temp\Saved.xlsm", "Saved.xlsm");
        Assert.Equal("Saved.xlsm", tracker.Current?.Display);
        Assert.Equal("Saved.xlsm", tracker.Current?.ProjectDisplay);

        var action = tracker.Poll(
            projectExists: true,
            hasSavedPath: true,
            workbookSaved: true,
            hasUnwritten: false,
            hasStandingDialogs: false,
            nowMs: 1_500,
            out var completed
        );

        Assert.Equal(PendingSaveAsCloseAction.CompleteAndClose, action);
        Assert.NotNull(completed);
        Assert.Equal("Saved.xlsm", completed!.Display);
        Assert.Equal("ThisWorkbook", completed.Component);
        Assert.Null(tracker.Current);
    }

    [Fact]
    public void CancelsAfterSaveAsDialogDismissedWithoutSavingEvenWithZeroEdits()
    {
        var tracker = new PendingSaveAsCloseTracker();
        tracker.Start("Book1", "Book1", "Module1", "Book1", nowMs: 10_000);

        // Save As opens.
        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: true, nowMs: 10_100, out _)
        );

        // User presses Escape / Cancel -> dialog disappears, still inside 1500ms settle grace.
        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: false, nowMs: 10_500, out _)
        );
        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: false, nowMs: 12_000, out _)
        );
        Assert.NotNull(tracker.Current);

        // Grace window elapses -> tracker auto-cancels so a later Ctrl+S never auto-closes the tab.
        Assert.Equal(
            PendingSaveAsCloseAction.Cancelled,
            tracker.Poll(true, false, false, false, hasStandingDialogs: false, nowMs: 12_001, out var completed)
        );
        Assert.Null(completed);
        Assert.Null(tracker.Current);
    }

    [Fact]
    public void ExplicitCommandCancelsImmediatelyWhileUnsavedButPreservesOnceSaved()
    {
        var tracker = new PendingSaveAsCloseTracker();
        tracker.Start("Book1", "Book1", "Module1", "Book1", nowMs: 1_000);

        Assert.False(tracker.CancelIfUnsaved(hasSavedPath: true));
        Assert.NotNull(tracker.Current);

        Assert.True(tracker.CancelIfUnsaved(hasSavedPath: false));
        Assert.Null(tracker.Current);
    }

    [Fact]
    public void LongOpenSaveAsDialogBeyondMaxWaitStillCompletesInsideDismissGrace()
    {
        var tracker = new PendingSaveAsCloseTracker();
        tracker.Start("Book1", "Book1", "Module1", null, nowMs: 0);

        // User spends 3 minutes browsing folders inside Save As (> 120s MaxWait).
        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: true, nowMs: 180_000, out _)
        );

        // Dialog closes at 185s; workbook rename/save finishes 250ms later.
        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: false, nowMs: 185_000, out _)
        );
        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: false, nowMs: 185_100, out _)
        );
        Assert.Equal(
            PendingSaveAsCloseAction.CompleteAndClose,
            tracker.Poll(
                true,
                hasSavedPath: true,
                workbookSaved: true,
                hasUnwritten: false,
                hasStandingDialogs: false,
                nowMs: 185_250,
                out var completed
            )
        );
        Assert.NotNull(completed);
        Assert.Null(completed!.ProjectDisplay);
    }

    [Fact]
    public void WaitsWhileUnwrittenEditsRemainAndCancelsIfProjectClosesOrTimesOut()
    {
        var tracker = new PendingSaveAsCloseTracker();
        tracker.Start("Book1", "Book1", "Module1", "Book1", nowMs: 5_000);

        // Saved path + clean workbook, but unwritten edits still held -> must not close yet.
        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(
                true,
                hasSavedPath: true,
                workbookSaved: true,
                hasUnwritten: true,
                hasStandingDialogs: false,
                nowMs: 5_200,
                out _
            )
        );
        Assert.NotNull(tracker.Current);

        // Project disappears -> cancels.
        Assert.Equal(
            PendingSaveAsCloseAction.Cancelled,
            tracker.Poll(projectExists: false, false, false, false, false, nowMs: 5_300, out _)
        );
        Assert.Null(tracker.Current);

        // Never saw dialog and exceeded 120s timeout -> cancels.
        tracker.Start("Book2", "Book2", "Module1", "Book2", nowMs: 1_000);
        Assert.Equal(
            PendingSaveAsCloseAction.Cancelled,
            tracker.Poll(true, false, false, false, hasStandingDialogs: false, nowMs: 121_001, out _)
        );
        Assert.Null(tracker.Current);
    }
}
