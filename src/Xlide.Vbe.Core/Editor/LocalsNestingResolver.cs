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

    /// <summary>
    /// Whether <paramref name="childExpression"/> is a direct indexed child of
    /// <paramref name="parentExpression"/> (e.g. <c>arr</c> -&gt; <c>arr(1)</c>,
    /// <c>arr(2)</c> -&gt; <c>arr(2,1)</c>, or jagged <c>arr(2)</c> -&gt; <c>arr(2)(0)</c>).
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
            // Jagged array child: `arr(2)` -> `arr(2)(0)`.
            if (child.StartsWith(parent, StringComparison.OrdinalIgnoreCase) && child[parent.Length] == '(')
            {
                return true;
            }

            // Multi-dimensional array slice: `arr(2)` -> `arr(2,1)` or `arr(2,1)` -> `arr(2,1,3)`.
            var stem = parent[..^1];
            return child.StartsWith(stem, StringComparison.OrdinalIgnoreCase)
                && child.Length > stem.Length + 1
                && child[stem.Length] == ',';
        }

        // Top-level array: `arr` -> `arr(1)`.
        return child.StartsWith(parent, StringComparison.OrdinalIgnoreCase) && child[parent.Length] == '(';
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
                return level + 1;
            }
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
