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
        var place = LocalsNestingResolver.ComputeParentPlace(depth, sibling, depth == 0 ? 0 : path[depth - 1].Place);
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

    [Theory]
    [InlineData(0, 0, LocalsNestingResolver.CollapsedState, false)]
    [InlineData(2, 0, LocalsNestingResolver.CollapsedState, false)]
    [InlineData(2, 0, LeafState, false)]
    [InlineData(2, 0, LocalsNestingResolver.ExpandedState, true)]
    [InlineData(1, 0, LocalsNestingResolver.ExpandedState, true)]
    [InlineData(4, 1, LeafState, true)]
    [InlineData(4, 2, LocalsNestingResolver.CollapsedState, true)]
    public void DetectsTruncationWhenLastRowIsNestedOrExpandedAtTopLevel(
        int rowCount,
        int lastDepth,
        int lastState,
        bool expected
    ) => Assert.Equal(expected, LocalsNestingResolver.IsReadingTruncated(rowCount, lastDepth, lastState));

    [Theory]
    [InlineData(false, "", "Variant(0 to 12, 0 to 18)", true)]
    [InlineData(false, "", "Variant/Variant(0 to 12, 0 to 18)", true)]
    [InlineData(false, "", "Long(0 to 3)", true)]
    [InlineData(false, "", "Collection/Collection", true)]
    [InlineData(false, "", "ReadSQLData/ReadSQLData", true)]
    [InlineData(false, "", "Variant()", false)]
    [InlineData(false, "", "Long()", false)]
    [InlineData(false, "", "Variant/String()", false)]
    [InlineData(false, "42", "Long", false)]
    [InlineData(false, "<Out of context>", "Variant/Empty", false)]
    [InlineData(true, "", "Variant()", true)]
    public void ComputesExpandabilityExcludingUnallocatedArrays(
        bool expanded,
        string value,
        string type,
        bool expected
    ) => Assert.Equal(expected, LocalsNestingResolver.IsRowExpandable(expanded, value, type));

    [Fact]
    public void ExpandedLastRowArrayAndExpandedEmptyModuleRecoverAtExpectedDepths()
    {
        // Case 1 (#608): `myarray` is the last row at depth 0 (Expanded, reachable = 2), so
        // `myarray(0)` -> `myarray(0,0)` -> `myarray(1)` all arrive through RecoverTail.
        var path = new List<LocalsNestingResolver.PathEntry>();
        var counts = new List<int>();
        const int reachable = 2;

        Place(path, counts, 0, "ReadSQLData", "", LocalsNestingResolver.CollapsedState, 0);
        Place(path, counts, 1, "myarray", "", LocalsNestingResolver.ExpandedState, 0);

        var slice0 = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "myarray(0)",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 1,
            isChainContinuation: false
        );
        Assert.Equal(1, slice0);
        Place(path, counts, 2, "myarray(0)", "", LeafState, slice0);

        var cell00 = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "myarray(0,0)",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 0,
            isChainContinuation: true
        );
        Assert.Equal(2, cell00);
        Place(path, counts, 3, "myarray(0,0)", "\"A0\"", LeafState, cell00);

        var slice1 = LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reachable,
            "myarray(1)",
            parentAvailable: true,
            parentIsListItem: true,
            parentPlace: 1,
            isChainContinuation: true
        );
        Assert.Equal(1, slice1);

        // Case 2 (#608): Expanding an empty module row (`ReadSQLData`, depth 0, Expanded, reachable = 1)
        // recovers following top-level locals at depth 0 instead of dropping them.
        var emptyModPath = new List<LocalsNestingResolver.PathEntry>();
        var emptyModCounts = new List<int>();
        Place(emptyModPath, emptyModCounts, 0, "ReadSQLData", "", LocalsNestingResolver.ExpandedState, 0);

        var followingLocal = LocalsNestingResolver.ResolveRecoveredDepth(
            emptyModPath,
            reachableCount: 1,
            "myarray",
            parentAvailable: true,
            parentIsListItem: false,
            parentPlace: null,
            isChainContinuation: false
        );
        Assert.Equal(0, followingLocal);
    }

    [Fact]
    public void TryResolveArrayChildDepthResolvesArraySlicesWithoutUiaParent()
    {
        var path = new List<LocalsNestingResolver.PathEntry>();
        var counts = new List<int>();
        Place(path, counts, 0, "ReadSQLData", "", LocalsNestingResolver.CollapsedState, 0);
        Place(path, counts, 1, "myarray", "", LocalsNestingResolver.ExpandedState, 0);
        Place(path, counts, 2, "myarray(0)", "", LeafState, 1);

        Assert.True(
            LocalsNestingResolver.TryResolveArrayChildDepth(path, reachableCount: 2, "myarray(0,18)", out var cellDepth)
        );
        Assert.Equal(2, cellDepth);

        Assert.True(
            LocalsNestingResolver.TryResolveArrayChildDepth(
                path,
                reachableCount: 2,
                "myarray(1)",
                out var nextSliceDepth
            )
        );
        Assert.Equal(1, nextSliceDepth);

        Assert.False(LocalsNestingResolver.TryResolveArrayChildDepth(path, reachableCount: 2, "otherVar", out _));
    }

    [Fact]
    public void ResolveShiftedRowIndexFindsUniqueRowAfterPrecedingExpansionAndRejectsAmbiguity()
    {
        (string Expression, int Depth)[] rows =
        [
            ("ReadSQLData", 0),
            ("myarray", 0),
            ("myarray(0)", 1),
            ("myarray(0,0)", 2),
            ("myarray(0,1)", 2),
            ("myarray(1)", 1),
            ("itemA", 0),
            ("Qty", 1),
            ("itemB", 0),
            ("Qty", 1)
        ];

        // Exact match at requested index returns immediately even when expression/depth is non-unique.
        Assert.Equal(7, LocalsNestingResolver.ResolveShiftedRowIndex(7, rows.Length, i => rows[i], "Qty", 1));

        // Stale requested index (3 -> shifted to 5 after myarray(0) expanded) resolves uniquely.
        Assert.Equal(5, LocalsNestingResolver.ResolveShiftedRowIndex(3, rows.Length, i => rows[i], "myarray(1)", 1));

        // Stale requested index for an ambiguous UDT field ("Qty" appears twice at depth 1) refuses to guess.
        Assert.Equal(-1, LocalsNestingResolver.ResolveShiftedRowIndex(4, rows.Length, i => rows[i], "Qty", 1));

        // Missing row returns -1.
        Assert.Equal(-1, LocalsNestingResolver.ResolveShiftedRowIndex(2, rows.Length, i => rows[i], "myarray(99)", 1));
    }

    [Fact]
    public void ResolveShiftedRowIndexDisambiguatesSameNamedWatchesByRootOrdinalOrContext()
    {
        (string Expression, int Depth, string Context, int RootOrdinal, bool Expandable)[] watches =
        [
            ("leadArr", 0, "Mod1.Inner", 0, true),
            ("leadArr(0)", 1, "", 0, false),
            ("leadArr(1)", 1, "", 0, false),
            ("sharedArr", 0, "Mod1.Outer", 1, false),
            ("sharedArr", 0, "Mod1.Inner", 2, true),
            ("sharedArr(0)", 1, "", 2, true),
            ("sharedArr", 0, "Mod1.Inner", 3, true),
            ("sharedArr(0)", 1, "", 3, true)
        ];

        // Shifted top-level watch ("sharedArr" moved from index 2 -> 4 after leadArr expanded)
        // resolves to rootOrdinal 2 even though rootOrdinal 1 and 3 also have Expression == "sharedArr".
        var resolvedTop = LocalsNestingResolver.ResolveShiftedRowIndex(
            requestedIndex: 2,
            watches.Length,
            i => (watches[i].Expression, watches[i].Depth),
            "sharedArr",
            depth: 0,
            isPreferred: i => watches[i].RootOrdinal == 2
        );
        Assert.Equal(4, resolvedTop);

        // Two identical expanded Watch subtrees ("sharedArr(0)" at depth 1 under root 2 vs root 3)
        // disambiguate cleanly by rootOrdinal.
        var resolvedChildRoot3 = LocalsNestingResolver.ResolveShiftedRowIndex(
            requestedIndex: 3,
            watches.Length,
            i => (watches[i].Expression, watches[i].Depth),
            "sharedArr(0)",
            depth: 1,
            isPreferred: i => watches[i].RootOrdinal == 3
        );
        Assert.Equal(7, resolvedChildRoot3);

        // If isPreferred matches multiple rows (for example two expandable "sharedArr" watches in
        // Mod1.Inner without a rootOrdinal), refuses to guess and returns -1.
        var ambiguousContext = LocalsNestingResolver.ResolveShiftedRowIndex(
            requestedIndex: 1,
            watches.Length,
            i => (watches[i].Expression, watches[i].Depth),
            "sharedArr",
            depth: 0,
            isPreferred: i => watches[i].Expandable && watches[i].Context == "Mod1.Inner"
        );
        Assert.Equal(-1, ambiguousContext);

        // If an earlier watch was removed so rootOrdinal shifted (isPreferred matches 0 rows),
        // falls back when only one overall (Expression, Depth) match exists.
        var uniqueFallback = LocalsNestingResolver.ResolveShiftedRowIndex(
            requestedIndex: 5,
            watches.Length,
            i => (watches[i].Expression, watches[i].Depth),
            "leadArr",
            depth: 0,
            isPreferred: i => watches[i].RootOrdinal == 99
        );
        Assert.Equal(0, uniqueFallback);
    }

    [Fact]
    public void IsArrayChildExpressionAcceptsSingleStepIntegerSubscriptsAndRejectsCompoundOrSkippedDimensions()
    {
        // Valid single-step 1D, negative LBound, 2D, 3D, jagged, and call-result array children.
        Assert.True(LocalsNestingResolver.IsArrayChildExpression("myarray", "myarray(0)"));
        Assert.True(LocalsNestingResolver.IsArrayChildExpression("myarray", "myarray(-5)"));
        Assert.True(LocalsNestingResolver.IsArrayChildExpression("myarray(0)", "myarray(0,18)"));
        Assert.True(LocalsNestingResolver.IsArrayChildExpression("myarray(0)", "myarray(0, -3)"));
        Assert.True(LocalsNestingResolver.IsArrayChildExpression("cube(1,2)", "cube(1,2,3)"));
        Assert.True(LocalsNestingResolver.IsArrayChildExpression("jagged(2)", "jagged(2)(0)"));
        Assert.True(LocalsNestingResolver.IsArrayChildExpression("GetRows()", "GetRows()(0)"));

        // Invalid: skipped dimensions or compound Watch expressions below an expanded array (#639).
        Assert.False(LocalsNestingResolver.IsArrayChildExpression("myarray", "myarray(1, 0)"));
        Assert.False(LocalsNestingResolver.IsArrayChildExpression("myarray(1)", "myarray(1, 0, 2)"));
        Assert.False(LocalsNestingResolver.IsArrayChildExpression("myarray", "myarray(1) + Foo(2)"));
        Assert.False(LocalsNestingResolver.IsArrayChildExpression("myarray(1)", "myarray(1, 0) + Bar(3)"));
        Assert.False(LocalsNestingResolver.IsArrayChildExpression("myarray", "myarray()"));
        Assert.False(LocalsNestingResolver.IsArrayChildExpression("myarray", "myarray(i)"));
    }
}
