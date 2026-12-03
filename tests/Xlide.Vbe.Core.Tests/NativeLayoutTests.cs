using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// What a starting session remembers of the native editor's arrangement (#191). The rule that
/// matters is which account wins when the record and the editor disagree, because one of the
/// two is this add-in's own hiding and the other is the developer's choice.
/// </summary>
public class NativeLayoutTests
{
    private static NativeLayout Showing(int[] windows, params string[] toolbars) =>
        new(windows, windows, toolbars, Restored: false);

    private static readonly NativeLayout Nothing = Showing([]);

    [Fact]
    public void AFirstRunRemembersWhatTheEditorShows()
    {
        var begun = NativeLayout.Begin(null, Showing([6, 7], "Standard", "Debug"), earlierVersionRan: false);

        Assert.Equal([6, 7], begun.Windows);
        Assert.Equal(["Standard", "Debug"], begun.Toolbars);
        Assert.False(begun.Restored);
    }

    [Fact]
    public void AFirstRunOnABareEditorRemembersNothing()
    {
        // No earlier version: an empty editor is how the developer keeps it.
        var begun = NativeLayout.Begin(null, Nothing, earlierVersionRan: false);

        Assert.Empty(begun.Windows);
        Assert.Empty(begun.Toolbars);
    }

    [Fact]
    public void AnEditorAnEarlierVersionEmptiedIsRememberedAsShipped()
    {
        var begun = NativeLayout.Begin(null, Nothing, earlierVersionRan: true);

        Assert.Equal([NativeLayout.ProjectExplorer, NativeLayout.Properties, NativeLayout.Toolbox], begun.Windows);
        Assert.Equal([NativeLayout.ProjectExplorer, NativeLayout.Properties], begun.Docked);
        Assert.Equal([NativeLayout.StandardToolbar], begun.Toolbars);
        Assert.False(begun.Restored);
    }

    [Fact]
    public void AnEarlierVersionThatLeftSomethingShowingIsReadAsItStands()
    {
        // Something visible means the editor was not emptied, so nothing is assumed.
        var begun = NativeLayout.Begin(null, Showing([], "Edit"), earlierVersionRan: true);

        Assert.Empty(begun.Windows);
        Assert.Equal(["Edit"], begun.Toolbars);
    }

    [Fact]
    public void AfterARestoreTheEditorIsTheTruth()
    {
        // The developer closed Properties natively after the last session put it back.
        var remembered = new NativeLayout([6, 7], [6, 7], ["Standard"], Restored: true);

        var begun = NativeLayout.Begin(remembered, Showing([6], "Standard"), earlierVersionRan: true);

        Assert.Equal([6], begun.Windows);
        Assert.False(begun.Restored);
    }

    [Fact]
    public void ASessionThatDiedKeepsItsRecord()
    {
        // Killed with the windows hidden: the editor shows nothing, and that is not a choice.
        var remembered = new NativeLayout([6, 7], [6], ["Standard"], Restored: false);

        var begun = NativeLayout.Begin(remembered, Nothing, earlierVersionRan: true);

        Assert.Equal([6, 7], begun.Windows);
        Assert.Equal([6], begun.Docked);
        Assert.Equal(["Standard"], begun.Toolbars);
    }

    [Fact]
    public void ASessionThatDiedAlsoTakesWhatIsNewlyShowing()
    {
        var remembered = new NativeLayout([6], [6], ["Standard"], Restored: false);

        var begun = NativeLayout.Begin(remembered, Showing([5], "standard", "Debug"), earlierVersionRan: true);

        Assert.Equal([5, 6], begun.Windows);
        Assert.Equal(["Standard", "Debug"], begun.Toolbars);
    }

    [Fact]
    public void AWindowPutDownLaterJoinsTheRecordOnce()
    {
        var layout = new NativeLayout([6, 7], [6, 7], ["Standard"], Restored: false);

        var noted = layout.WithWindow(NativeLayout.Toolbox);

        Assert.Equal([6, 7, 10], noted.Windows);
        Assert.Same(noted, noted.WithWindow(NativeLayout.Toolbox));
        Assert.Equal([6, 7], layout.Windows);
    }

    [Fact]
    public void ARecordRoundTrips()
    {
        var layout = new NativeLayout([4, 6], [6], ["Standard", "Edit"], Restored: true);

        var read = NativeLayout.Parse(layout.ToJson());

        Assert.NotNull(read);
        Assert.Equal(layout.Windows, read.Windows);
        Assert.Equal(layout.Docked, read.Docked);
        Assert.Equal(layout.Toolbars, read.Toolbars);
        Assert.True(read.Restored);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("not json")]
    [InlineData("[1, 2]")]
    [InlineData("{ \"windows\": \"six\" }")]
    public void AnUnreadableRecordIsNoRecord(string? json)
    {
        Assert.Null(NativeLayout.Parse(json));
    }

    [Fact]
    public void ARecordWithMissingListsReadsThemEmpty()
    {
        var read = NativeLayout.Parse("{ \"restored\": true }");

        Assert.NotNull(read);
        Assert.Empty(read.Windows);
        Assert.Empty(read.Docked);
        Assert.Empty(read.Toolbars);
        Assert.True(read.Restored);
    }
}
