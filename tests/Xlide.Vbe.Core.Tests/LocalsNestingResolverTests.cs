using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class LocalsNestingResolverTests
{
    private const int LeafState = 3;

    private static List<LocalsNestingResolver.PathEntry> Place(
        List<LocalsNestingResolver.PathEntry> path,
        List<int> counts,
        int rowIndex,
        string expression,
        string value,
        int state,
        int depth
    )
    {
        depth = Math.Clamp(depth, 0, path.Count);
        var keep = depth < path.Count ? depth + 1 : depth;

        if (path.Count > depth)
        {
            path.RemoveRange(depth, path.Count - depth);
        }

        if (counts.Count > keep)
        {
            counts.RemoveRange(keep, counts.Count - keep);
        }

        while (counts.Count <= depth)
        {
            counts.Add(0);
        }

        var sibling = counts[depth]++;
        var place = LocalsNestingResolver.ComputeParentPlace(
            depth,
            sibling,
            depth == 0 ? 0 : path[depth - 1].Place
        );
        path.Add(new LocalsNestingResolver.PathEntry(rowIndex, place, expression, value, state));
        return path;
    }

    [Fact]
    public void UdtFieldsKeepNestingWhenChainWalkCrossesExpandedUdtAfterExpandedArray()
    {
        // Reproduces #555: Module1 (0), nums (1, expanded) -> nums(1..3) (reachable = 5),
        // followed in RecoverTail by expanded UDT `it` (5), `Name` (6, delivered via GetNextSibling
        // as isChainContinuation=true because 8 top-level vars exceed display index 5), `Qty` (7),
        // and scalars v..z (8..12).
        var path = new List<LocalsNestingResolver.PathEntry>();
        var counts = new List<int>();
        const int reachable = 5;

        Place(path, counts, 0, "Module1", "", LocalsNestingResolver.CollapsedState, 0);
        Place(path, counts, 1, "nums", "", LocalsNestingResolver.ExpandedState, 0);
        Place(path, counts, 2, "nums(1)", "0", LeafState, 1);
        Place(path, counts, 3, "nums(2)", "0", LeafState, 1);
        Place(path, counts, 4, "nums(3)", "0", LeafState, 1);

        // Row 5: `it` recovered via click; UIA parent is ListControl.
        var itDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "it",
            parentAvailable: true,
            parentIsListItem: false,
            parentPlace: null,
            isChainContinuation: false
        );
        Assert.Equal(0, itDepth);
        Place(path, counts, 5, "it", "", LeafState, itDepth);

        // Row 6: `Name` delivered by GetNextSibling(it) (isChainContinuation = true!), parentPlace = 2 (`it`).
        var nameDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "Name",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 2,
            isChainContinuation: true,
            previousDepth: 0,
            previousState: LeafState
        );
        Assert.Equal(1, nameDepth);
        Place(path, counts, 6, "Name", "\"\"", LeafState, nameDepth);

        // Row 7: `Qty` recovered via click; parentPlace = 2 (`it`).
        var qtyDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "Qty",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 2,
            isChainContinuation: false
        );
        Assert.Equal(1, qtyDepth);
        Place(path, counts, 7, "Qty", "3", LeafState, qtyDepth);

        // Row 8: `v` returns to top-level even if chained via GetNextSibling.
        var vDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "v",
            parentAvailable: true,
            parentIsListItem: false,
            parentPlace: null,
            isChainContinuation: true,
            previousDepth: 1,
            previousState: LeafState
        );
        Assert.Equal(0, vDepth);
    }

    [Fact]
    public void NestedUdtAndArrayOfUdtMaintainMultiLevelDepthsInTail()
    {
        var path = new List<LocalsNestingResolver.PathEntry>();
        var counts = new List<int>();
        const int reachable = 3;

        Place(path, counts, 0, "Module1", "", LocalsNestingResolver.CollapsedState, 0);
        Place(path, counts, 1, "nums", "", LocalsNestingResolver.ExpandedState, 0);
        Place(path, counts, 2, "nums(1)", "0", LeafState, 1);

        // `outer` (depth 0, place 2) -> `first` (depth 1, place 3) -> `inner` (depth 1, place 4)
        // -> `Qty` (depth 2, parentPlace 4) -> `tag` (depth 1, parentPlace 2).
        Place(path, counts, 3, "outer", "", LeafState, 0);
        Place(path, counts, 4, "first", "\"a\"", LeafState, 1);
        var innerDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "inner",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 2,
            isChainContinuation: true
        );
        Assert.Equal(1, innerDepth);
        Place(path, counts, 5, "inner", "", LeafState, innerDepth);

        var innerQtyDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "Qty",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 4,
            isChainContinuation: true
        );
        Assert.Equal(2, innerQtyDepth);
        Place(path, counts, 6, "Qty", "3", LeafState, innerQtyDepth);

        var tagDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "tag",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 2,
            isChainContinuation: true
        );
        Assert.Equal(1, tagDepth);
        Place(path, counts, 7, "tag", "\"ok\"", LeafState, tagDepth);

        // `items` (depth 0, place 3) -> `items(1)` (depth 1, place 4) -> `Qty` (depth 2, parentPlace 4)
        // -> `items(2)` (depth 1, parentPlace 3, place 5) -> `Qty` (depth 2, parentPlace 5).
        Place(path, counts, 8, "items", "", LeafState, 0);
        var item1Depth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "items(1)",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 3,
            isChainContinuation: true
        );
        Assert.Equal(1, item1Depth);
        Place(path, counts, 9, "items(1)", "", LeafState, item1Depth);

        var item1QtyDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "Qty",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 4,
            isChainContinuation: true
        );
        Assert.Equal(2, item1QtyDepth);
        Place(path, counts, 10, "Qty", "7", LeafState, item1QtyDepth);

        var item2Depth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "items(2)",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 3,
            isChainContinuation: true
        );
        Assert.Equal(1, item2Depth);
        Place(path, counts, 11, "items(2)", "", LeafState, item2Depth);

        var item2QtyDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "Qty",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 5,
            isChainContinuation: false
        );
        Assert.Equal(2, item2QtyDepth);
    }

    [Fact]
    public void CollapsedContainerFromInitialWalkDoesNotCaptureRecoveredSiblingsOnPlaceCollision()
    {
        var path = new List<LocalsNestingResolver.PathEntry>();
        var counts = new List<int>();
        const int reachable = 4;

        // `wb` is at place 1 (Expanded); its second child `ActiveChart` is ALSO at place 1,
        // has empty Value, and is explicitly Collapsed from the initial walk.
        Place(path, counts, 0, "Module1", "", LocalsNestingResolver.CollapsedState, 0);
        Place(path, counts, 1, "wb", "", LocalsNestingResolver.ExpandedState, 0);
        Place(path, counts, 2, "Application", "", LocalsNestingResolver.CollapsedState, 1);
        Place(path, counts, 3, "ActiveChart", "", LocalsNestingResolver.CollapsedState, 1);

        // The next sibling of ActiveChart inside wb reports parentPlace = 1 (`wb`, not `ActiveChart`).
        var nextMemberDepth = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "ActiveSheet",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 1,
            isChainContinuation: true
        );
        Assert.Equal(1, nextMemberDepth);
    }

    [Fact]
    public void MultiDimensionalAndJaggedArrayExpressionsResolveEvenAcrossChains()
    {
        var path = new List<LocalsNestingResolver.PathEntry>();
        var counts = new List<int>();
        const int reachable = 2;

        Place(path, counts, 0, "wb", "", LocalsNestingResolver.ExpandedState, 0);
        Place(path, counts, 1, "Name", "\"Book1\"", LeafState, 1);

        Place(path, counts, 2, "grid", "", LeafState, 0);
        var slice1 = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "grid(1)",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 1,
            isChainContinuation: true
        );
        Assert.Equal(1, slice1);
        Place(path, counts, 3, "grid(1)", "", LeafState, slice1);

        var cell11 = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "grid(1,1)",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 0,
            isChainContinuation: true
        );
        Assert.Equal(2, cell11);
        Place(path, counts, 4, "grid(1,1)", "10", LeafState, cell11);

        // Stepping back up from `grid(1,1)` to `grid(2)` resolves cleanly to depth 1.
        var slice2 = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "grid(2)",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 1,
            isChainContinuation: true
        );
        Assert.Equal(1, slice2);
        Place(path, counts, 5, "grid(2)", "", LeafState, slice2);

        // Jagged child `grid(2)(0)` resolves cleanly to depth 2.
        var jagged = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "grid(2)(0)",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 1,
            isChainContinuation: true
        );
        Assert.Equal(2, jagged);
    }
}
