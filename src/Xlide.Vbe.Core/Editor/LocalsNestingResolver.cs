namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Pure depth-resolution rules for rows recovered below an expanded block in VBE7's Locals window
/// (<c>LocalsReader.RecoverTail</c>).
///
/// Below an expanded block, VBE7's UI Automation provider reports every recovered row as a leaf
/// (<c>ExpandCollapseState = LeafNode</c>) and its <c>GetNextSibling</c> walks raw display indices
/// up to the current parent's child count without stopping when a recovered container is expanded
/// (#555). Resolving every recovered row against its enclosing path via expression hierarchy
/// (for arrays, #496) and its UIA parent's sibling ordinal keeps UDT fields, nested structures,
/// and following top-level locals at their true depths.
/// </summary>
public static class LocalsNestingResolver
{
    public const int CollapsedState = 0;
    public const int ExpandedState = 1;

    /// <summary>
    /// Whether an initial UIA walk of VBE7's Locals or Watch list stopped before the end of the
    /// painted rows and needs tail recovery.
    ///
    /// VBE7's UIA provider stops after the last child of an expanded row (leaving the last
    /// reachable row at <c>depth &gt; 0</c>), AND stops on an expanded top-level row itself when
    /// it is the last row in the list or has zero children (leaving <c>depth == 0</c> with
    /// <c>state == ExpandedState</c>, #608).
    /// </summary>
    public static bool IsReadingTruncated(int rowCount, int lastDepth, int lastState) =>
        rowCount > 0 && (lastDepth > 0 || lastState == ExpandedState);

    /// <summary>
    /// Whether a VBA type string represents an unallocated dynamic array (e.g. <c>Variant()</c>,
    /// <c>Long()</c>, <c>Variant/String()</c>), which has no bounds or elements to expand.
    /// </summary>
    public static bool IsUnallocatedArrayType(string type) =>
        type
            .TrimEnd()
            .EndsWith("()", StringComparison.Ordinal);

    /// <summary>
    /// Whether a Locals or Watch row should display an expand/collapse toggle.
    /// </summary>
    public static bool IsRowExpandable(bool expanded, string value, string type) =>
        expanded || (value.Length == 0 && !IsUnallocatedArrayType(type));

    /// <summary>One open ancestor in the Locals reading path.</summary>
    public readonly record struct PathEntry(int RowIndex, int Place, string Expression, string Value, int State);

    /// <summary>
    /// Computes the VBE7 UIA parent-link ordinal for a row placed at <paramref name="depth"/>
    /// with 0-based <paramref name="siblingIndex"/> among its parent's rows.
    ///
    /// VBE7 encodes a parent's runtime ID suffix as the row index that parent would occupy if
    /// only its own ancestor chain were expanded: <c>siblingIndex</c> at depth 0, and
    /// <c>parentPlace + 1 + siblingIndex</c> at depth &gt; 0 (#555). Because every deeper level
    /// adds at least 1, every open ancestor in the path has a strictly increasing, collision-free
    /// ordinal.
    /// </summary>
    public static int ComputeParentPlace(int depth, int siblingIndex, int parentPlace) =>
        depth == 0 ? siblingIndex : parentPlace + 1 + siblingIndex;

    /// <summary>
    /// Whether <paramref name="candidate"/> can act as an expanded container enclosing a
    /// recovered descendant row.
    ///
    /// Rows from the initial UIA walk (<c>RowIndex &lt; reachableCount</c>) carry reliable expand
    /// states, so only rows explicitly reporting <see cref="ExpandedState"/> may enclose children.
    /// Rows recovered via selection (<c>RowIndex &gt;= reachableCount</c>) are reported by VBE7 as
    /// leaves even when expanded, so any non-collapsed row with an empty Value column may head a
    /// block.
    /// </summary>
    public static bool IsEligibleContainer(PathEntry candidate, int reachableCount) =>
        candidate.State == ExpandedState
            || (candidate.RowIndex >= reachableCount
                && candidate.State != CollapsedState
                && candidate.Value.Length == 0);

    private static bool IsSingleIntegerSubscript(ReadOnlySpan<char> span)
    {
        var trimmed = span.Trim();

        if (trimmed.IsEmpty)
        {
            return false;
        }

        if (trimmed[0] is '-' or '+')
        {
            trimmed = trimmed[1..];
        }

        if (trimmed.IsEmpty)
        {
            return false;
        }

        foreach (var ch in trimmed)
        {
            if (ch is < '0' or > '9')
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Whether <paramref name="childExpression"/> is a direct single-step indexed child of
    /// <paramref name="parentExpression"/> (e.g. <c>arr</c> -&gt; <c>arr(1)</c>,
    /// <c>arr(2)</c> -&gt; <c>arr(2,1)</c>, or jagged <c>arr(2)</c> -&gt; <c>arr(2)(0)</c>),
    /// rejecting skipped dimensions (<c>arr</c> -&gt; <c>arr(1,0)</c>) and compound Watch
    /// expressions (<c>arr(1) + Foo(2)</c>) (#639).
    /// </summary>
    public static bool IsArrayChildExpression(string parentExpression, string childExpression)
    {
        var parent = parentExpression.Trim();
        var child = childExpression.Trim();

        if (parent.Length == 0 || child.Length <= parent.Length + 1 || !child.EndsWith(')'))
        {
            return false;
        }

        if (parent.EndsWith(')') && parent.IndexOf('(') > 0)
        {
            // Jagged array or array-returning call child: `arr(2)` -> `arr(2)(0)`, `GetArr()` -> `GetArr()(0)`.
            if (
                child.Length > parent.Length + 2
                && child.StartsWith(parent, StringComparison.OrdinalIgnoreCase)
                && child[parent.Length] == '('
            )
            {
                return IsSingleIntegerSubscript(child.AsSpan(parent.Length + 1, child.Length - parent.Length - 2));
            }

            // Multi-dimensional array slice: `arr(2)` -> `arr(2,1)` or `arr(2,1)` -> `arr(2,1,3)`.
            var stem = parent[..^1];
            return child.StartsWith(stem, StringComparison.OrdinalIgnoreCase)
                && child.Length > stem.Length + 2
                && child[stem.Length] == ','
                && IsSingleIntegerSubscript(child.AsSpan(stem.Length + 1, child.Length - stem.Length - 2));
        }

        // Top-level array: `arr` -> `arr(1)` or `arr(-3)`.
        return child.Length > parent.Length + 2
            && child.StartsWith(parent, StringComparison.OrdinalIgnoreCase)
            && child[parent.Length] == '('
            && IsSingleIntegerSubscript(child.AsSpan(parent.Length + 1, child.Length - parent.Length - 2));
    }

    /// <summary>
    /// Resolves a recovered row's nesting depth strictly from array expression hierarchy when
    /// <paramref name="expression"/> is a direct indexed child of an open ancestor in
    /// <paramref name="path"/>, avoiding any cross-thread UIA parent lookup (#639).
    /// </summary>
    public static bool TryResolveArrayChildDepth(
        IReadOnlyList<PathEntry> path,
        int reachableCount,
        string expression,
        out int depth
    )
    {
        // For array elements (e.g. `arr(2)` or `arr(2,1)`), the expression hierarchy itself
        // uniquely names the enclosing container in `path` without risking sibling index
        // collisions when `arr(1)` (level 1, at 0) would otherwise shadow `arr` (level 0, at 0)
        // (#496).
        for (
            var level = path.Count - 1;
            level >= 0;
            level--
        )
        {
            var candidate = path[level];

            if (
                IsEligibleContainer(candidate, reachableCount)
                && IsArrayChildExpression(candidate.Expression, expression)
            )
            {
                depth = level + 1;
                return true;
            }
        }

        depth = 0;
        return false;
    }

    /// <summary>
    /// Resolves a row index for a queued expand/collapse click against the latest snapshot.
    /// Returns <paramref name="requestedIndex"/> when it still matches <paramref name="expression"/>
    /// and <paramref name="depth"/> (and <paramref name="isPreferred"/> when supplied); otherwise
    /// returns the unique preferred match (for example matching Watch root ordinal or procedure
    /// context) or the unique overall match when an earlier expand/collapse shifted sibling
    /// positions (#639), or <c>-1</c> if ambiguous or absent.
    /// </summary>
    public static int ResolveShiftedRowIndex(
        int requestedIndex,
        int rowCount,
        Func<int, (string Expression, int Depth)> describeRow,
        string expression,
        int depth,
        Func<int, bool>? isPreferred = null
    )
    {
        if (rowCount <= 0)
        {
            return -1;
        }

        if (requestedIndex >= 0 && requestedIndex < rowCount)
        {
            var atRequested = describeRow(requestedIndex);

            if (
                atRequested.Depth == depth
                && string.Equals(atRequested.Expression, expression, StringComparison.Ordinal)
                && (isPreferred is null || isPreferred(requestedIndex))
            )
            {
                return requestedIndex;
            }
        }

        var foundAll = -1;
        var allMatches = 0;
        var foundPreferred = -1;
        var preferredMatches = 0;

        for (var i = 0; i < rowCount; i++)
        {
            var candidate = describeRow(i);

            if (candidate.Depth == depth && string.Equals(candidate.Expression, expression, StringComparison.Ordinal))
            {
                allMatches++;
                foundAll = i;

                if (isPreferred is not null && isPreferred(i))
                {
                    preferredMatches++;
                    foundPreferred = i;
                }
            }
        }

        if (preferredMatches == 1)
        {
            return foundPreferred;
        }

        if (preferredMatches > 1)
        {
            return -1;
        }

        return allMatches == 1 ? foundAll : -1;
    }

    /// <summary>
    /// Determines the nesting depth of a row recovered inside <c>RecoverTail</c>.
    /// </summary>
    public static int ResolveRecoveredDepth(
        IReadOnlyList<PathEntry> path,
        int reachableCount,
        string expression,
        bool parentAvailable,
        bool parentIsListItem,
        int? parentPlace,
        bool isChainContinuation = false,
        int previousDepth = 0,
        int previousState = -1
    )
    {
        if (TryResolveArrayChildDepth(path, reachableCount, expression, out var arrayDepth))
        {
            return arrayDepth;
        }

        if (!parentAvailable)
        {
            if (isChainContinuation && previousState == ExpandedState)
            {
                return previousDepth + 1;
            }

            return Math.Max(0, path.Count - 2);
        }

        if (!parentIsListItem)
        {
            return 0;
        }

        for (var level = path.Count - 1; level >= 0 && parentPlace is not null; level--)
        {
            var candidate = path[level];

            if (candidate.Place == parentPlace && IsEligibleContainer(candidate, reachableCount))
            {
                return level + 1;
            }
        }

        // Unmatched, the likeliest answer: one level up from the row above.
        return Math.Max(0, path.Count - 2);
    }
}
