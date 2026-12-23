using System;
using System.Linq;
using Xlide.Vbe.Core.Changes;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// The restore planner: what each module held at a boundary, worked out from the rounds after it.
///
/// The planner is the half of restore that can be wrong quietly - the applying half either writes
/// or refuses in words - so every shape that carries risk is pinned here without a host: rename
/// chains, the pure-rename entry that holds no text, a name freed by a removal and taken by a new
/// module, and the boundary cases at zero and at the newest round.
/// </summary>
public sealed class RestoreTargetsTests
{
    private static readonly DateTimeOffset Noon = new(2026, 8, 30, 12, 0, 0, TimeSpan.Zero);

    private static DateTimeOffset At(int minute) => Noon.AddMinutes(minute);

    /// <summary>One closed round doing one thing, so tests read as the story they stage.</summary>
    private static void Round(
        ChangeLog log,
        int minute,
        string module,
        ChangeKind kind,
        string? before,
        string? after,
        string? from = null,
        string? componentKind = null
    )
    {
        log.Record(module, kind, before, after, "claude", At(minute), from, componentKind);
        log.Close(null, At(minute));
    }

    [Fact]
    public void AModuleWrittenAfterTheBoundaryRestoresToItsFirstBefore()
    {
        var log = new ChangeLog();
        Round(log, 0, "Ledger", ChangeKind.Written, "v1", "v2");
        Round(log, 1, "Ledger", ChangeKind.Written, "v2", "v3");
        Round(log, 2, "Ledger", ChangeKind.Written, "v3", "v4");

        var target = Assert.Single(log.RestoreTargets(1));
        Assert.Equal("Ledger", target.Module);
        Assert.Equal("Ledger", target.NameNow);
        Assert.True(target.ExistedAtBoundary);

        // After round 1 (v1 -> v2) the module held v2, which is also round 2's before - the
        // planner reads it off the first touch after the boundary.
        Assert.Equal("v2", log.TextOf(target.TextKey));
    }

    [Fact]
    public void BoundaryZeroMeansBeforeEverything()
    {
        var log = new ChangeLog();
        Round(log, 0, "Ledger", ChangeKind.Written, "original", "changed");

        var target = Assert.Single(log.RestoreTargets(0));
        Assert.Equal("original", log.TextOf(target.TextKey));
    }

    [Fact]
    public void TheNewestBoundaryPlansNothing()
    {
        var log = new ChangeLog();
        Round(log, 0, "Ledger", ChangeKind.Written, "v1", "v2");

        Assert.Empty(log.RestoreTargets(1));
    }

    [Fact]
    public void AModuleUntouchedAfterTheBoundaryIsNotInThePlan()
    {
        var log = new ChangeLog();
        Round(log, 0, "Ledger", ChangeKind.Written, "a", "b");
        Round(log, 1, "Other", ChangeKind.Written, "x", "y");

        var target = Assert.Single(log.RestoreTargets(1));
        Assert.Equal("Other", target.Module);
    }

    [Fact]
    public void AModuleAddedAfterTheBoundaryDidNotExistThere()
    {
        var log = new ChangeLog();
        Round(log, 0, "Ledger", ChangeKind.Written, "a", "b");
        Round(log, 1, "Fresh", ChangeKind.Added, null, "body", componentKind: "class");

        var target = Assert.Single(log.RestoreTargets(1));
        Assert.Equal("Fresh", target.Module);
        Assert.False(target.ExistedAtBoundary);
        Assert.Null(target.TextKey);
        Assert.Equal("class", target.ComponentKind);
    }

    [Fact]
    public void ARemovedModuleRestoresWithItsLastWordsAndItsKind()
    {
        var log = new ChangeLog();
        Round(log, 0, "Ledger", ChangeKind.Written, "a", "b");
        Round(log, 1, "Ledger", ChangeKind.Removed, "b", null, componentKind: "standard");

        var target = Assert.Single(log.RestoreTargets(0));
        Assert.True(target.ExistedAtBoundary);
        Assert.Equal("a", log.TextOf(target.TextKey));
        Assert.Equal("standard", target.ComponentKind);
    }

    [Fact]
    public void ARenameChainIsFollowedToTheCurrentName()
    {
        var log = new ChangeLog();
        Round(log, 0, "B", ChangeKind.Renamed, null, null, from: "A");
        Round(log, 1, "C", ChangeKind.Renamed, null, null, from: "B");
        Round(log, 2, "C", ChangeKind.Written, "v1", "v2");

        var target = Assert.Single(log.RestoreTargets(0));
        Assert.Equal("A", target.Module);
        Assert.Equal("C", target.NameNow);
        Assert.True(target.ExistedAtBoundary);
        Assert.Equal("v1", log.TextOf(target.TextKey));
    }

    [Fact]
    public void APureRenameSettlesTheNameAndNotTheText()
    {
        var log = new ChangeLog();
        Round(log, 0, "Accounts", ChangeKind.Renamed, null, null, from: "Ledger");

        var target = Assert.Single(log.RestoreTargets(0));
        Assert.Equal("Ledger", target.Module);
        Assert.Equal("Accounts", target.NameNow);
        Assert.True(target.ExistedAtBoundary);

        // A rename carries no text, so there is nothing to write - only the name to carry back.
        Assert.Null(target.TextKey);
    }

    [Fact]
    public void ANameFreedByARemovalAndTakenByANewModuleIsTwoIdentities()
    {
        var log = new ChangeLog();
        Round(log, 0, "Ledger", ChangeKind.Written, "old text", "doomed");
        Round(log, 1, "Ledger", ChangeKind.Removed, "doomed", null, componentKind: "standard");
        Round(log, 2, "Ledger", ChangeKind.Added, null, "reborn", componentKind: "class");

        var targets = log.RestoreTargets(0);
        Assert.Equal(2, targets.Count);

        // The original: existed, restores to its first before, a standard module.
        var original = Assert.Single(targets, one => one.ExistedAtBoundary);
        Assert.Equal("old text", log.TextOf(original.TextKey));
        Assert.Equal("standard", original.ComponentKind);

        // The reborn one: did not exist at the boundary, so restoring removes it - and it is a
        // class, which is exactly why one name must not be one identity.
        var reborn = Assert.Single(targets, one => !one.ExistedAtBoundary);
        Assert.Equal("class", reborn.ComponentKind);
    }

    [Fact]
    public void AModuleAddedAndRemovedAfterTheBoundaryNeverExistedThere()
    {
        var log = new ChangeLog();
        Round(log, 0, "Fleeting", ChangeKind.Added, null, "hello");
        Round(log, 1, "Fleeting", ChangeKind.Removed, "hello", null);

        Assert.Empty(log.RestoreTargets(0));
    }

    [Fact]
    public void OnlyClosedRoundsArePlannedFrom()
    {
        var log = new ChangeLog();
        Round(log, 0, "Ledger", ChangeKind.Written, "v1", "v2");
        log.Record("Ledger", ChangeKind.Written, "v2", "v3", "claude", At(1));

        // The running round is invisible to the plan; the caller closes it first.
        var target = Assert.Single(log.RestoreTargets(0));
        Assert.Equal("v1", log.TextOf(target.TextKey));
    }

    [Fact]
    public void TheKindSurvivesARenameWithinTheRound()
    {
        var log = new ChangeLog();
        log.Record("Ledger", ChangeKind.Written, "a", "b", "claude", At(0), componentKind: "class");
        log.Record("Accounts", ChangeKind.Renamed, null, null, "claude", At(0), from: "Ledger");
        log.Close(null, At(0));

        var entry = Assert.Single(
            log
                .Rounds()
                .Single().Entries
        );
        Assert.Equal("class", entry.ComponentKind);
        Assert.Equal("Accounts", entry.Module);
    }

    [Fact]
    public void SameRoundRemoveThenAddPreservesBothIdentities()
    {
        var log = new ChangeLog();
        log.Record("Ledger", ChangeKind.Removed, "original", null, "claude", At(0), componentKind: "standard");
        log.Record("Ledger", ChangeKind.Added, null, "reborn", "claude", At(1), componentKind: "class");
        log.Close(null, At(2));

        var targets = log.RestoreTargets(0);
        Assert.Equal(2, targets.Count);

        var original = Assert.Single(targets, one => one.ExistedAtBoundary);
        Assert.Equal("original", log.TextOf(original.TextKey));
        Assert.Equal("standard", original.ComponentKind);

        var reborn = Assert.Single(targets, one => !one.ExistedAtBoundary);
        Assert.Null(reborn.TextKey);
        Assert.Equal("class", reborn.ComponentKind);
    }

    [Fact]
    public void SameRoundAddThenRemoveNeverCreatesAPhantomModuleOnRestore()
    {
        var log = new ChangeLog();
        log.Record("Scratch", ChangeKind.Added, null, "temp", "claude", At(0), componentKind: "standard");
        log.Record("Scratch", ChangeKind.Removed, "temp", null, "claude", At(1), componentKind: "standard");
        log.Close(null, At(2));

        Assert.Empty(log.RestoreTargets(0));
    }

    [Fact]
    public void SameRoundRemoveThenRenameIntoFreedNamePreservesBothIdentities()
    {
        var log = new ChangeLog();
        log.Record("A", ChangeKind.Written, "a-orig", "a-new", "claude", At(0), componentKind: "standard");
        log.Record("B", ChangeKind.Removed, "b-orig", null, "claude", At(1), componentKind: "standard");
        log.Record("B", ChangeKind.Renamed, null, null, "claude", At(2), from: "A", componentKind: "standard");
        log.Close(null, At(3));

        var targets = log.RestoreTargets(0);
        Assert.Equal(2, targets.Count);

        var a = Assert.Single(targets, one => one.Module == "A");
        Assert.True(a.ExistedAtBoundary);
        Assert.Equal("B", a.NameNow);
        Assert.Equal("a-orig", log.TextOf(a.TextKey));

        var b = Assert.Single(targets, one => one.Module == "B");
        Assert.True(b.ExistedAtBoundary);
        Assert.Equal("B", b.NameNow);
        Assert.Equal("b-orig", log.TextOf(b.TextKey));
    }

    [Fact]
    public void SameRoundAddRemoveAddAndRenameDoesNotResurrectRemovedEntry()
    {
        var log = new ChangeLog();
        log.Record("Temp", ChangeKind.Added, null, "v1", "claude", At(0), componentKind: "standard");
        log.Record("Temp", ChangeKind.Removed, "v1", null, "claude", At(1), componentKind: "standard");
        log.Record("Temp", ChangeKind.Added, null, "v2", "claude", At(2), componentKind: "standard");
        log.Record("Final", ChangeKind.Renamed, null, null, "claude", At(3), from: "Temp", componentKind: "standard");
        log.Close(null, At(4));

        var targets = log.RestoreTargets(0);
        Assert.All(targets, target => Assert.False(target.ExistedAtBoundary));
        var final = Assert.Single(targets, target => target.NameNow == "Final");
        Assert.Null(final.TextKey);
    }

    [Fact]
    public void SameRoundRenameSwapPreservesBothIdentities()
    {
        var log = new ChangeLog();
        log.Record("A", ChangeKind.Written, "a-orig", "a-1", "claude", At(0), componentKind: "standard");
        log.Record("B", ChangeKind.Written, "b-orig", "b-1", "claude", At(1), componentKind: "standard");
        log.Record("Temp", ChangeKind.Renamed, null, null, "claude", At(2), from: "A", componentKind: "standard");
        log.Record("A", ChangeKind.Renamed, null, null, "claude", At(3), from: "B", componentKind: "standard");
        log.Record("B", ChangeKind.Renamed, null, null, "claude", At(4), from: "Temp", componentKind: "standard");
        log.Close(null, At(5));

        var targets = log.RestoreTargets(0);
        Assert.Equal(2, targets.Count);

        var a = Assert.Single(targets, one => one.Module == "A");
        Assert.True(a.ExistedAtBoundary);
        Assert.Equal("B", a.NameNow);
        Assert.Equal("a-orig", log.TextOf(a.TextKey));

        var b = Assert.Single(targets, one => one.Module == "B");
        Assert.True(b.ExistedAtBoundary);
        Assert.Equal("A", b.NameNow);
        Assert.Equal("b-orig", log.TextOf(b.TextKey));
    }

    [Fact]
    public void SameRoundRenameAddAndSecondRenameKeepsNewModuleDistinct()
    {
        var log = new ChangeLog();
        log.Record("B", ChangeKind.Renamed, null, null, "claude", At(0), from: "A", componentKind: "standard");
        log.Record("A", ChangeKind.Added, null, "new-a", "claude", At(1), componentKind: "class");
        log.Record("C", ChangeKind.Renamed, null, null, "claude", At(2), from: "B", componentKind: "standard");
        log.Close(null, At(3));

        var targets = log.RestoreTargets(0);
        Assert.Equal(2, targets.Count);

        var original = Assert.Single(targets, one => one.ExistedAtBoundary);
        Assert.Equal("A", original.Module);
        Assert.Equal("C", original.NameNow);

        var added = Assert.Single(targets, one => !one.ExistedAtBoundary);
        Assert.Equal("A", added.Module);
        Assert.Equal("A", added.NameNow);
        Assert.Equal("class", added.ComponentKind);
    }

    [Fact]
    public void AddedEntryAlwaysStartsAFreshIdentityEvenIfNameWasTracked()
    {
        var log = new ChangeLog();
        Round(log, 0, "Mod1", ChangeKind.Written, "v1", "v2", componentKind: "standard");
        Round(log, 1, "Mod1", ChangeKind.Added, null, "fresh", componentKind: "class");

        var targets = log.RestoreTargets(0);
        Assert.Equal(2, targets.Count);
        var original = Assert.Single(targets, one => one.ExistedAtBoundary);
        Assert.Equal("v1", log.TextOf(original.TextKey));
        var added = Assert.Single(targets, one => !one.ExistedAtBoundary);
        Assert.Equal("class", added.ComponentKind);
    }

    [Fact]
    public void RemovedAddedModuleCannotDeleteAnExistingModuleRenamedToItsFreedName()
    {
        var log = new ChangeLog();
        Round(log, 0, "Scratch", ChangeKind.Added, null, "temp", componentKind: "standard");
        Round(log, 1, "Scratch", ChangeKind.Removed, "temp", null, componentKind: "standard");
        Round(log, 2, "Scratch", ChangeKind.Renamed, null, null, from: "Ledger", componentKind: "standard");

        var only = Assert.Single(log.RestoreTargets(0));
        Assert.True(only.ExistedAtBoundary);
        Assert.Equal("Ledger", only.Module);
        Assert.Equal("Scratch", only.NameNow);
        Assert.Null(only.TextKey);
    }

    [Fact]
    public void RemovedRenamedModuleDoesNotCollideWithAnotherModuleRenamedToItsFreedName()
    {
        var log = new ChangeLog();
        Round(log, 0, "B", ChangeKind.Renamed, null, null, from: "Zebra", componentKind: "standard");
        Round(log, 1, "B", ChangeKind.Removed, "zebra-code", null, componentKind: "standard");
        Round(log, 2, "B", ChangeKind.Renamed, null, null, from: "Alpha", componentKind: "standard");

        var targets = log.RestoreTargets(0);
        Assert.Equal(2, targets.Count);

        var alpha = Assert.Single(targets, one => one.Module == "Alpha");
        Assert.True(alpha.ExistedAtBoundary);
        Assert.Equal("B", alpha.NameNow);
        Assert.Null(alpha.TextKey);

        var zebra = Assert.Single(targets, one => one.Module == "Zebra");
        Assert.True(zebra.ExistedAtBoundary);
        Assert.Equal("Zebra", zebra.NameNow);
        Assert.Equal("zebra-code", log.TextOf(zebra.TextKey));
    }
}
