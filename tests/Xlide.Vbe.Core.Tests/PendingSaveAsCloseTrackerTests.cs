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
                hasWritableSavedPath: false,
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
            hasWritableSavedPath: true,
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

        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: true, nowMs: 10_100, out _)
        );

        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: false, nowMs: 10_500, out _)
        );
        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: false, nowMs: 12_000, out _)
        );
        Assert.NotNull(tracker.Current);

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

        Assert.False(tracker.CancelIfUnsaved(hasWritableSavedPath: true));
        Assert.NotNull(tracker.Current);

        Assert.True(tracker.CancelIfUnsaved(hasWritableSavedPath: false));
        Assert.Null(tracker.Current);
    }

    [Fact]
    public void LongOpenSaveAsDialogBeyondMaxWaitStillCompletesInsideDismissGrace()
    {
        var tracker = new PendingSaveAsCloseTracker();
        tracker.Start("Book1", "Book1", "Module1", null, nowMs: 0);

        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(true, false, false, false, hasStandingDialogs: true, nowMs: 180_000, out _)
        );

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
                hasWritableSavedPath: true,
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

        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(
                true,
                hasWritableSavedPath: true,
                workbookSaved: true,
                hasUnwritten: true,
                hasStandingDialogs: false,
                nowMs: 5_200,
                out _
            )
        );
        Assert.NotNull(tracker.Current);

        Assert.Equal(
            PendingSaveAsCloseAction.Cancelled,
            tracker.Poll(projectExists: false, false, false, false, false, nowMs: 5_300, out _)
        );
        Assert.Null(tracker.Current);

        tracker.Start("Book2", "Book2", "Module1", "Book2", nowMs: 1_000);
        Assert.Equal(
            PendingSaveAsCloseAction.Cancelled,
            tracker.Poll(true, false, false, false, hasStandingDialogs: false, nowMs: 121_001, out _)
        );
        Assert.Null(tracker.Current);
    }

    [Fact]
    public void BatchesSiblingCloseAllTargetsAndAdoptsProjectAndComponentRenames()
    {
        var tracker = new PendingSaveAsCloseTracker();
        tracker.Start("Book1", "Book1", "Module1", "Book1", nowMs: 1_000);

        Assert.True(tracker.AddTarget("Book1", "Module2", "Book1"));
        Assert.True(tracker.AddTarget("book1", "module2", "Book1"));
        Assert.False(tracker.AddTarget("OtherBook.xlsm", "Module3", "OtherBook.xlsm"));

        Assert.Equal(2, tracker.Current?.Targets.Count);

        tracker.AdoptComponentRename("Book1", "Module2", "Module2Renamed");
        tracker.AdoptRename("Book1", "Book1", @"C:\Temp\SavedCopy.xlsm", "SavedCopy.xlsm");

        // While still read-only / unwritable, does not complete even if workbook reports clean.
        Assert.Equal(
            PendingSaveAsCloseAction.None,
            tracker.Poll(
                true,
                hasWritableSavedPath: false,
                workbookSaved: true,
                hasUnwritten: false,
                hasStandingDialogs: false,
                nowMs: 1_200,
                out _
            )
        );

        var action = tracker.Poll(
            true,
            hasWritableSavedPath: true,
            workbookSaved: true,
            hasUnwritten: false,
            hasStandingDialogs: false,
            nowMs: 1_400,
            out var completed
        );

        Assert.Equal(PendingSaveAsCloseAction.CompleteAndClose, action);
        Assert.NotNull(completed);
        Assert.Equal(2, completed!.Targets.Count);
        Assert.Equal("Module1", completed.Targets[0].Component);
        Assert.Equal("SavedCopy.xlsm", completed.Targets[0].ProjectDisplay);
        Assert.Equal("Module2Renamed", completed.Targets[1].Component);
        Assert.Equal("SavedCopy.xlsm", completed.Targets[1].ProjectDisplay);
    }
}
