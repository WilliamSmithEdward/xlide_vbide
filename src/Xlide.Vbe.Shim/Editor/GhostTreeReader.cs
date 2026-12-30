using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Shared tree-list reading, tail recovery, and expand/collapse toggling for VBE7's native
/// Locals and Watches ghost palettes.
///
/// Both windows host VBE7's tree-list control, whose UI Automation provider shares the same
/// quirks:
///   1. Child lists on individual rows go stale or omit rows after collapse/expand cycles, so the
///      walk reads the list's flat display chain (<c>descendRows: false</c>) and tracks nesting
///      itself.
///   2. Below an expanded row, UIA stops early: after the last child of a middle expanded row
///      (<c>Depth &gt; 0</c>), or on the expanded top-level row itself when it is the last row in
///      the list or has zero children (<c>Depth == 0</c> with <c>State == Expanded</c>, #608).
///      <see cref="RecoverTail"/> selects past the truncation point in the off-screen ghost and
///      resolves recovered row depths through <see cref="LocalsNestingResolver"/>.
///   3. Toggling tries <see cref="IUIAutomationExpandCollapsePattern"/> first (verifying an actual
///      state transition so DPI scaling, font size, and Watch icon offsets do not matter) and falls
///      back to a DPI-scaled click on the row's expander for recovered rows whose UIA pattern does
///      not transition.
/// </summary>
internal abstract class GhostTreeReader<TRow> : GhostWindowReader where TRow : struct
{
    protected readonly record struct RowMeta(string Expression, string Value, string Type, int Depth);

    /// <summary>A row as a walk found it: parsed, its identity and expand state, its live element.</summary>
    protected sealed record WalkedRow(
        TRow Row,
        string Text,
        string? Identity,
        int State,
        ComHandle<IUIAutomationElement>? Element
    );

    /// <summary>One reading's rows, optional context, and list element; owns every live element it holds.</summary>
    protected sealed class RowsReading : IDisposable
    {
        public string? Context;
        public List<WalkedRow> Rows = [];
        public ComHandle<IUIAutomationElement>? List;
        public nint ListWindow;

        /// <summary>The rows the list itself reaches; any after them were recovered by selection.</summary>
        public int Reachable;

        /// <summary>Total ListItem elements seen during the initial walk before truncation.</summary>
        public int RawItemCount;

        /// <summary>The reachable rows stopped before the end of the painted list, so rows may follow.</summary>
        public bool Truncated;

        /// <summary>Whether this reading recovered the rows below the block itself.</summary>
        public bool TailRead;
        public string Structure = string.Empty;

        /// <summary>The identities of the rows read so far, so a recovery stops where it meets one.</summary>
        public HashSet<string> Seen = new(StringComparer.Ordinal);

        /// <summary>
        /// The rows that enclose the last row read, outermost first, each with its place among
        /// its parent's rows; and how many rows each open level has had so far.
        /// </summary>
        public List<(int Row, int Place)> Path = [];
        public List<int> Counts = [];

        public void Dispose()
        {
            foreach (var row in Rows) row.Element?.Dispose();

            Rows.Clear();
            List?.Dispose();
            List = null;
        }
    }

    /// <summary>
    /// The rows recovered below an expanded block at the last recovery, the reachable-row
    /// signature they were recovered against, and the session tail epoch (bumped on execution
    /// steps, call-stack frame switches, Immediate evaluations, value edits, watch dialogs, and
    /// break-mode module writes so stationary Break Mode editing never re-polls tail recovery, #638).
    /// </summary>
    private List<TRow>? _tail;
    private string? _tailFor;
    private long _tailEpoch;

    /// <summary>More rows below an expanded block than any typical interactive expansion.</summary>
    private const int MaxTailRows = 512;
    private const uint WmKeyDown = 0x0100;
    private const uint WmKeyUp = 0x0101;
    private const nint VkHome = 0x24;
    private const nint VkDown = 0x28;
    private const nint VkDelete = 0x2E;
    private ComHandle<IUIAutomationTreeWalker>? _walker;

    protected GhostTreeReader(nint window, string who) : base(window, who) { }

    public void ClearTailCache()
    {
        _tail = null;
        _tailFor = null;
        _tailEpoch = 0;
    }

    protected virtual bool WantExtraControlType(int controlType) => false;

    protected virtual void OnExtraElement(RowsReading reading, WalkedElement element) { }

    protected virtual bool MatchesRowTarget(TRow row, string expression, string? context) =>
        string.Equals(DescribeRow(row).Expression, expression, StringComparison.Ordinal);

    protected abstract void UpdateHeaders(IReadOnlyList<string>? headerNames);

    protected abstract TRow? ParseRowText(string text);

    protected abstract RowMeta DescribeRow(TRow row);

    protected abstract TRow WithDepth(TRow row, int depth);

    protected abstract TRow WithExpandState(TRow row, bool expandable, bool expanded);

    /// <summary>
    /// Horizontal offset (in 96-DPI pixels) from a row's left edge to the center of its expander
    /// box when falling back to a synthetic Win32 click.
    /// </summary>
    protected virtual int ExpanderOffsetPx(int depth) => 6 + Math.Clamp(depth, 0, 10) * 14;

    protected (string? Context, List<TRow> Rows)? ReadTree(long tailEpoch = 0, Func<bool>? shouldCancel = null)
    {
        bool TailDue(string structure) => _tail is null || structure != _tailFor || tailEpoch != _tailEpoch;

        if (ReadAll(tailDue: TailDue, needLive: false, shouldCancel: shouldCancel) is not { } reading)
        {
            return null;
        }

        string? context;
        List<TRow> rows;

        using (reading)
        {
            if (shouldCancel?.Invoke() == true)
            {
                return null;
            }

            context = reading.Context;
            rows = [.. reading.Rows.Select(row => row.Row)];

            if (reading.Truncated && reading.TailRead)
            {
                _tail = [.. rows.Skip(reading.Reachable)];
                _tailFor = reading.Structure;
                _tailEpoch = tailEpoch;
            }

            else if (reading.Truncated)
            {
                rows.AddRange(_tail ?? []);
            }

            else
            {
                _tail = null;
                _tailFor = null;
                _tailEpoch = tailEpoch;
            }
        }

        for (var i = 0; i < rows.Count; i++)
        {
            var meta = DescribeRow(rows[i]);
            var expanded = i + 1 < rows.Count && DescribeRow(rows[i + 1]).Depth > meta.Depth;
            var expandable = LocalsNestingResolver.IsRowExpandable(expanded, meta.Value, meta.Type);
            rows[i] = WithExpandState(rows[i], expandable, expanded);
        }

        return (context, rows);
    }

    private RowsReading? ReadAll(Func<string, bool> tailDue, bool needLive = false, Func<bool>? shouldCancel = null)
    {
        var reading = new RowsReading();
        List<string>? headerNames = null;
        List<(string Text, string? Identity, int State, ComHandle<IUIAutomationElement>? Element)>? rawItems = null;
        var walked = TryWalk(
            type => type is UiAutomationIds.ListItemControl
                or UiAutomationIds.ListControl
                or UiAutomationIds.HeaderItemControl
                || WantExtraControlType(type),
            element =>
            {
                if (element.ControlType == UiAutomationIds.HeaderItemControl)
                {
                    var trimmedHeader = element.Text.Trim();

                    if (trimmedHeader.Length > 0)
                    {
                        (headerNames ??= []).Add(trimmedHeader);
                    }
                }

                else if (element.ControlType == UiAutomationIds.ListItemControl)
                {
                    (rawItems ??= []).Add(
                        (
                            element.Text,
                            element.Identity,
                            element.State,
                            needLive ? ComHandle<IUIAutomationElement>.Borrow(element.Element) : null
                        )
                    );
                }

                else if (element.ControlType == UiAutomationIds.ListControl)
                {
                    if (reading.ListWindow == 0)
                    {
                        reading.ListWindow = element.Window;
                    }

                    if (needLive && reading.List is null)
                    {
                        reading.List = ComHandle<IUIAutomationElement>.Borrow(element.Element);
                    }
                }

                else
                {
                    OnExtraElement(reading, element);
                }
            },
            live: needLive,
            descendRows: false,
            shouldCancel: shouldCancel
        );

        if (!walked || shouldCancel?.Invoke() == true)
        {
            if (rawItems is not null)
            {
                foreach (var item in rawItems) item.Element?.Dispose();
            }

            reading.Dispose();
            return null;
        }

        // Resolve live headers AFTER the full walk so UIA tree order never causes first-poll
        // list items to be parsed before headers arrive (#545).
        UpdateHeaders(headerNames);
        reading.RawItemCount = rawItems?.Count ?? 0;

        if (rawItems is not null)
        {
            foreach (var item in rawItems)
            {
                if (ParseRowText(item.Text) is { } row)
                {
                    reading.Rows.Add(new WalkedRow(row, item.Text, item.Identity, item.State, item.Element));
                }

                else
                {
                    item.Element?.Dispose();
                }
            }
        }

        try
        {
            reading.Structure = (reading.Context ?? string.Empty)
                + "\n"
                + string.Join('\n', reading.Rows.Select(row => $"{row.Identity} {row.State} {row.Text}"));

            for (var i = 0; i < reading.Rows.Count; i++)
            {
                Place(reading, i, i == 0 ? 0 : ChainDepth(reading.Rows[i - 1]));
            }

            reading.Reachable = reading.Rows.Count;
            var lastDepth = reading.Rows.Count > 0 ? DescribeRow(reading.Rows[^1].Row).Depth : 0;
            var lastState = reading.Rows.Count > 0 ? reading.Rows[^1].State : -1;
            reading.Truncated = LocalsNestingResolver.IsReadingTruncated(reading.Rows.Count, lastDepth, lastState);

            if (reading.Truncated && tailDue(reading.Structure) && shouldCancel?.Invoke() != true)
            {
                if (!needLive)
                {
                    // Tail recovery needs live UIA elements for the list and recovered rows.
                    reading.Dispose();
                    return ReadAll(tailDue, needLive: true, shouldCancel: shouldCancel);
                }

                RecoverTail(reading, shouldCancel);

                if (shouldCancel?.Invoke() != true)
                {
                    reading.TailRead = true;
                }
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"{Who}: the rows' nesting could not be read: {ex.Message}");
        }

        return reading;
    }

    private int ChainDepth(WalkedRow previous) =>
        DescribeRow(previous.Row).Depth + (previous.State == UiAutomationIds.Expanded ? 1 : 0);

    private void Place(RowsReading reading, int index, int depth)
    {
        var rows = reading.Rows;
        depth = Math.Clamp(depth, 0, reading.Path.Count);
        rows[index] = rows[index] with { Row = WithDepth(rows[index].Row, depth) };

        if (rows[index].Identity is { } identity) reading.Seen.Add(identity);

        // A row one deeper than the path opens a new block, whose count starts again.
        var keep = depth < reading.Path.Count ? depth + 1 : depth;

        if (reading.Path.Count > depth) reading.Path.RemoveRange(depth, reading.Path.Count - depth);

        if (reading.Counts.Count > keep) reading.Counts.RemoveRange(keep, reading.Counts.Count - keep);

        while (reading.Counts.Count <= depth) reading.Counts.Add(0);

        var sibling = reading.Counts[depth]++;
        var place = LocalsNestingResolver.ComputeParentPlace(
            depth,
            sibling,
            depth == 0 ? 0 : reading.Path[depth - 1].Place
        );
        reading.Path.Add((index, place));
    }

    private int RecoveredDepth(
        RowsReading reading,
        ComHandle<IUIAutomationElement> element,
        string expression,
        bool isChainContinuation
    )
    {
        var path = new LocalsNestingResolver.PathEntry[reading.Path.Count];

        for (var i = 0; i < reading.Path.Count; i++)
        {
            var (rowIndex, at) = reading.Path[i];
            var candidate = reading.Rows[rowIndex];
            var candidateMeta = DescribeRow(candidate.Row);
            path[i] = new LocalsNestingResolver.PathEntry(
                rowIndex,
                at,
                candidateMeta.Expression,
                candidateMeta.Value,
                candidate.State
            );
        }

        var previous = reading.Rows.Count > 0 ? reading.Rows[^1] : null;
        var previousDepth = previous is null ? 0 : DescribeRow(previous.Row).Depth;
        var previousState = previous?.State ?? -1;

        var parentAvailable = false;
        var parentIsListItem = false;
        int? parentPlace = null;

        if (
            Walker() is { } walker
            && walker.Target.GetParentElementBuildCache(element.Pointer, ElementRequest, out var parentPointer) >= 0
            && parentPointer != 0
        )
        {
            using var parent = ComHandle<IUIAutomationElement>.Own(parentPointer);

            if (parent is not null)
            {
                parentAvailable = true;
                var controlType = parent.Target.GetCachedPropertyValue(
                    UiAutomationIds.ControlTypeProperty,
                    out var kind
                )
                    >= 0
                    ? kind.TakeInt32()
                    : 0;
                parentIsListItem = controlType == UiAutomationIds.ListItemControl;

                if (parentIsListItem)
                {
                    parentPlace = parent.Target.GetCachedPropertyValue(
                        UiAutomationIds.RuntimeIdProperty,
                        out var runtimeId
                    )
                        >= 0
                        ? DisplayIndex(runtimeId.TakeRuntimeId())
                        : null;
                }
            }
        }

        return LocalsNestingResolver.ResolveRecoveredDepth(
            path,
            reading.Reachable,
            expression,
            parentAvailable,
            parentIsListItem,
            parentPlace,
            isChainContinuation,
            previousDepth,
            previousState
        );
    }

    private static int? DisplayIndex(string? identity) =>
        identity is not null
            && identity.LastIndexOf('.') is var dot
            and >= 0
                && int.TryParse(
                    identity.AsSpan(dot + 1),
                    System.Globalization.NumberStyles.None,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out var index
                )
                ? index
                : null;

    private ComHandle<IUIAutomationTreeWalker>? Walker()
    {
        if (
            _walker is null
                && Automation is { } automation
                && automation.GetRawViewWalker(out var pointer) >= 0
                && pointer != 0
        )
        {
            _walker = ComHandle<IUIAutomationTreeWalker>.Own(pointer);
        }

        return _walker;
    }

    private static void PostKey(nint window, nint virtualKey, int count = 1)
    {
        for (var i = 0; i < count; i++)
        {
            Win32.PostMessage(window, WmKeyDown, virtualKey, 0);
            Win32.PostMessage(window, WmKeyUp, virtualKey, 0);
        }
    }

    private static void SelectDisplayRowByKeys(nint listWindow, int displayRowIndex)
    {
        PostKey(listWindow, VkHome);

        if (displayRowIndex > 0)
        {
            PostKey(listWindow, VkDown, displayRowIndex);
        }
    }

    /// <summary>
    /// Recovers rows below an expanded block without calling <c>SelectionItemPattern.Select()</c>
    /// or posting <c>WM_LBUTTONDOWN</c> (both of which steal Win32 focus and foreground onto the
    /// off-screen ghost palette, causing caret blinking and lost keystrokes while editing in Break
    /// Mode, #638). Instead, posts non-focusing <c>VK_HOME</c> / <c>VK_DOWN</c> key messages
    /// directly to <see cref="RowsReading.ListWindow"/> and page-scrolls near the viewport bottom
    /// so each <c>GetNextSiblingElementBuildCache</c> chain reads up to a full page at once.
    /// </summary>
    private void RecoverTail(RowsReading reading, Func<bool>? shouldCancel = null)
    {
        if (
            shouldCancel?.Invoke() == true
            || reading.List is not { } list
            || reading.ListWindow == 0
            || reading.Rows.Count == 0
            || Walker() is not { } walker
        )
        {
            return;
        }

        using var selection = Pattern<IUIAutomationSelectionPattern>(
            list,
            UiAutomationIds.SelectionPatternId,
            UiAutomationIds.SelectionPattern
        );
        using var scroll = Pattern<IUIAutomationScrollPattern>(
            list,
            UiAutomationIds.ScrollPatternId,
            UiAutomationIds.ScrollPattern
        );

        if (selection is null)
        {
            return;
        }

        var restore = scroll is not null && scroll.Target.GetCurrentVerticalScrollPercent(out var percent) >= 0
            ? percent
            : (double?)null;
        var recovered = 0;
        var firstStep = true;
        var pendingDownSteps = Math.Max(1, reading.RawItemCount);
        string? lastSelectedIdentity = null;
        var seenNudges = 0;

        try
        {
            while (recovered < MaxTailRows && shouldCancel?.Invoke() != true)
            {
                if (firstStep)
                {
                    SelectDisplayRowByKeys(reading.ListWindow, pendingDownSteps);
                    firstStep = false;
                }

                else
                {
                    PostKey(reading.ListWindow, VkDown, Math.Max(1, pendingDownSteps));
                }

                if (shouldCancel?.Invoke() == true)
                {
                    break;
                }

                // Answered on the host UI thread after the posted key messages queued ahead of it.
                using var selected = SelectedRow(selection);

                if (selected is null)
                {
                    Log.Verbose($"{Who}: tail stop: no selected row after key step");
                    break;
                }

                if (
                    shouldCancel?.Invoke() == true
                    || selected.Target.BuildUpdatedCache(ElementRequest, out var currentPointer) < 0
                    || currentPointer == 0
                )
                {
                    break;
                }

                var current = ComHandle<IUIAutomationElement>.Own(currentPointer);
                var before = reading.Rows.Count;

                try
                {
                    var initialFound = current is not null ? Describe(current.Pointer, 0) : null;
                    var selectedIdentity = initialFound?.Identity;

                    if (
                        selectedIdentity is not null
                            && string.Equals(selectedIdentity, lastSelectedIdentity, StringComparison.Ordinal)
                    )
                    {
                        Log.Verbose($"{Who}: tail stop: selection clamped at {selectedIdentity}");
                        break;
                    }

                    lastSelectedIdentity = selectedIdentity;

                    if (selectedIdentity is not null && reading.Seen.Contains(selectedIdentity))
                    {
                        if (seenNudges < 2)
                        {
                            seenNudges++;
                            pendingDownSteps = 1;
                            continue;
                        }

                        Log.Verbose($"{Who}: tail stop: already seen {selectedIdentity}");
                        break;
                    }

                    seenNudges = 0;

                    while (current is not null && recovered < MaxTailRows && shouldCancel?.Invoke() != true)
                    {
                        // A chain is taken only while it runs to the next row on screen.
                        var first = reading.Rows.Count == before;
                        var found = first ? initialFound : Describe(current.Pointer, 0);

                        if (found is null || found.Value.Identity is null)
                        {
                            Log.Verbose($"{Who}: tail stop: unreadable element (first={first})");
                            break;
                        }

                        if (reading.Seen.Contains(found.Value.Identity))
                        {
                            Log.Verbose(
                                $"{Who}: tail stop: already seen {found.Value.Identity} '{found.Value.Text}' (first={first})"
                            );
                            break;
                        }

                        if (ParseRowText(found.Value.Text) is not { } parsed)
                        {
                            Log.Verbose($"{Who}: tail stop: unparsed '{found.Value.Text}' (first={first})");
                            break;
                        }

                        if (!first && DisplayIndex(found.Value.Identity) != DisplayIndex(reading.Rows[^1].Identity) + 1)
                        {
                            Log.Verbose(
                                $"{Who}: tail stop: non-consecutive {found.Value.Identity} after {reading.Rows[^1].Identity}"
                            );
                            break;
                        }

                        var depth = RecoveredDepth(
                            reading,
                            current,
                            DescribeRow(parsed).Expression,
                            isChainContinuation: !first
                        );
                        var owned = current;
                        current = null;
                        reading.Rows.Add(
                            new WalkedRow(parsed, found.Value.Text, found.Value.Identity, found.Value.State, owned)
                        );
                        Place(reading, reading.Rows.Count - 1, depth);
                        recovered++;

                        if (recovered < MaxTailRows && shouldCancel?.Invoke() != true)
                        {
                            current = walker.Target.GetNextSiblingElementBuildCache(
                                owned.Pointer,
                                ElementRequest,
                                out var nextPointer
                            )
                                >= 0
                                ? ComHandle<IUIAutomationElement>.Own(nextPointer)
                                : null;
                        }
                    }
                }

                finally
                {
                    current?.Dispose();
                }

                var added = reading.Rows.Count - before;

                if (added <= 0)
                {
                    break;
                }

                pendingDownSteps = added;
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"{Who}: recovering the rows below an expanded object stopped: {ex.Message}");
        }

        finally
        {
            if (restore is { } back && scroll is not null && shouldCancel?.Invoke() != true)
            {
                _ = scroll.Target.SetScrollPercent(UiAutomationIds.NoScroll, back);
            }
        }

        Log.Verbose($"{Who}: recovered {recovered} row(s) below an expanded object");
    }

    private static ComHandle<TPattern>? Pattern<TPattern>(
        ComHandle<IUIAutomationElement> element,
        int patternId,
        in Guid interfaceId
    ) where TPattern : class =>
        element.Target.GetCurrentPatternAs(patternId, in interfaceId, out var pointer) >= 0 && pointer != 0
            ? ComHandle<TPattern>.Own(pointer)
            : null;

    private static (double X, double Y, double Width, double Height)? CurrentBounds(IUIAutomationElement element) =>
        element.GetCurrentPropertyValue(UiAutomationIds.BoundingRectangleProperty, out var bounds) >= 0
            ? bounds.TakeRectangle()
            : null;

    private static ComHandle<IUIAutomationElement>? SelectedRow(ComHandle<IUIAutomationSelectionPattern> selection)
    {
        if (selection.Target.GetCurrentSelection(out var arrayPointer) < 0 || arrayPointer == 0) return null;

        using var array = ComHandle<IUIAutomationElementArray>.Own(arrayPointer);
        return array is not null
            && array.Target.GetLength(out var count) >= 0
            && count > 0
            && array.Target.GetElement(0, out var pointer) >= 0
            ? ComHandle<IUIAutomationElement>.Own(pointer)
            : null;
    }

    /// <summary>
    /// Selects a top-level (<c>Depth == 0</c>) row in VBE7's native tree-list control via
    /// non-focusing <c>VK_HOME</c>/<c>VK_DOWN</c> key messages, verifies through UIA
    /// <see cref="IUIAutomationSelectionPattern"/> that the selected row matches the target, and
    /// optionally deletes it in place via <c>VK_DELETE</c> (#636).
    /// </summary>
    public bool SelectTopLevelRow(
        int preferredIndex,
        string expression,
        string? context,
        bool deleteSelected = false,
        Func<bool>? shouldCancel = null
    )
    {
        if (string.IsNullOrEmpty(expression) || shouldCancel?.Invoke() == true)
        {
            return false;
        }

        using var reading = ReadAll(tailDue: _ => false, needLive: true, shouldCancel: shouldCancel);

        if (reading is null || shouldCancel?.Invoke() == true)
        {
            return false;
        }

        int FindTargetIndex()
        {
            if (
                preferredIndex >= 0
                && preferredIndex < reading.Rows.Count
                && DescribeRow(reading.Rows[preferredIndex].Row).Depth == 0
                && MatchesRowTarget(reading.Rows[preferredIndex].Row, expression, context)
            )
            {
                return preferredIndex;
            }

            var best = -1;
            var bestDistance = int.MaxValue;

            for (var i = 0; i < reading.Rows.Count; i++)
            {
                if (
                    DescribeRow(reading.Rows[i].Row).Depth == 0
                    && MatchesRowTarget(reading.Rows[i].Row, expression, context)
                )
                {
                    var distance = preferredIndex >= 0 ? Math.Abs(i - preferredIndex) : i;

                    if (distance < bestDistance)
                    {
                        bestDistance = distance;
                        best = i;
                    }
                }
            }

            return best;
        }

        var targetIndex = FindTargetIndex();

        if (targetIndex < 0 && reading.Truncated)
        {
            RecoverTail(reading, shouldCancel);
            targetIndex = FindTargetIndex();
        }

        if (
            shouldCancel?.Invoke() == true
            || targetIndex < 0
            || targetIndex >= reading.Rows.Count
            || reading.List is not { } list
            || reading.ListWindow == 0
        )
        {
            return false;
        }

        var targetRow = reading.Rows[targetIndex];
        SelectDisplayRowByKeys(reading.ListWindow, targetIndex);

        using var selection = Pattern<IUIAutomationSelectionPattern>(
            list,
            UiAutomationIds.SelectionPatternId,
            UiAutomationIds.SelectionPattern
        );

        if (selection is null)
        {
            return false;
        }

        var verified = false;

        for (var attempt = 0; attempt < 12 && shouldCancel?.Invoke() != true; attempt++)
        {
            Thread.Sleep(25);

            using var selected = SelectedRow(selection);

            if (
                selected is null
                    || selected.Target.BuildUpdatedCache(ElementRequest, out var selectedPointer) < 0
                    || selectedPointer == 0
            )
            {
                continue;
            }

            using var cached = ComHandle<IUIAutomationElement>.Own(selectedPointer);

            if (cached is null || Describe(cached.Pointer, 0) is not { } found)
            {
                continue;
            }

            if (
                string.Equals(found.Text, targetRow.Text, StringComparison.Ordinal)
                || (ParseRowText(found.Text) is { } parsedSel && MatchesRowTarget(parsedSel, expression, context))
            )
            {
                verified = true;
                break;
            }
        }

        if (!verified || shouldCancel?.Invoke() == true)
        {
            Log.Verbose($"{Who}: select '{expression}' row {targetIndex} could not verify selection");
            return false;
        }

        if (deleteSelected)
        {
            PostKey(reading.ListWindow, VkDelete);
            _tail = null;
            Thread.Sleep(45);
            Log.Verbose($"{Who}: deleted '{expression}' at row {targetIndex}");
        }

        return true;
    }

    /// <summary>
    /// Asks VBE's native tree-list control to expand or collapse a row at the break.
    ///
    /// Tries UIA <see cref="IUIAutomationExpandCollapsePattern"/> first and confirms an actual
    /// state transition before returning; falls back to a DPI-scaled click on the row's expander
    /// box for recovered rows where VBE7's pattern reports <c>LeafNode</c> without toggling.
    /// </summary>
    public void Toggle(int rowIndex, string expression, int depth, Func<bool>? shouldCancel = null)
    {
        if (rowIndex < 0 || rowIndex > 10000 || shouldCancel?.Invoke() == true) return;

        using var reading = ReadAll(tailDue: _ => false, needLive: true, shouldCancel: shouldCancel);

        if (reading is null || shouldCancel?.Invoke() == true) return;

        // The tail is recovered only when the row asked for lies in it.
        if (rowIndex >= reading.Rows.Count && reading.Truncated)
        {
            RecoverTail(reading, shouldCancel);
        }

        if (
            shouldCancel?.Invoke() == true
            || rowIndex >= reading.Rows.Count
            || reading.List is not { } list
            || reading.ListWindow == 0
        )
        {
            return;
        }

        var target = reading.Rows[rowIndex];
        var targetMeta = DescribeRow(target.Row);

        if (
            target.Element is not { } element
            || targetMeta.Depth != depth
            || !string.Equals(targetMeta.Expression, expression, StringComparison.Ordinal)
            || CurrentBounds(list.Target) is not { } box
        )
        {
            return;
        }

        var currentlyExpanded = (rowIndex + 1 < reading.Rows.Count
            && DescribeRow(reading.Rows[rowIndex + 1].Row).Depth > depth)
            || (rowIndex < reading.Reachable && target.State == UiAutomationIds.Expanded);

        // Tier 1: UIA ExpandCollapsePattern on rows from the initial walk (rowIndex < Reachable),
        // where VBE7 reports ExpandCollapseState reliably and transitions 0/3 -> 1 or 1 -> 0.
        // Recovered tail rows (rowIndex >= Reachable) are reported by VBE7 as LeafNode (3) even
        // after Expand() succeeds, so calling Expand() and then falling back to a click would
        // double-toggle them back closed; recovered rows go directly to the click path below.
        if (rowIndex < reading.Reachable)
        {
            using var expandPattern = Pattern<IUIAutomationExpandCollapsePattern>(
                element,
                UiAutomationIds.ExpandCollapsePatternId,
                UiAutomationIds.ExpandCollapsePattern
            );

            if (expandPattern is not null)
            {
                var beforeState = expandPattern.Target.GetCurrentExpandCollapseState(out var current) >= 0
                    ? current
                    : -1;
                var wantExpand = !currentlyExpanded;
                var canTrustCollapse = !wantExpand && beforeState == UiAutomationIds.Expanded;
                var hr = wantExpand ? expandPattern.Target.Expand() : expandPattern.Target.Collapse();
                var afterState = expandPattern.Target.GetCurrentExpandCollapseState(out var updated) >= 0
                    ? updated
                    : -1;
                var transitioned = hr >= 0
                    && (wantExpand
                        ? afterState == UiAutomationIds.Expanded
                        : canTrustCollapse && afterState != UiAutomationIds.Expanded);

                if (transitioned)
                {
                    Log.Verbose(
                        $"{Who}: toggle '{expression}' row {rowIndex} via UIA ({(wantExpand ? "expand" : "collapse")} {beforeState}->{afterState})"
                    );
                    _tail = null;
                    return;
                }

                Log.Verbose(
                    $"{Who}: UIA toggle '{expression}' row {rowIndex} did not transition ({beforeState}->{afterState}, hr=0x{hr:X8}); falling back to click"
                );
            }
        }

        // Tier 2: DPI-scaled synthetic click on the row's expander box. Always move VBE7's list
        // selection onto rowIndex first via non-focusing VK_HOME/VK_DOWN keys (#638): otherwise
        // RecoverTail leaves the last tail row selected off-screen, and VBE7's WM_LBUTTONDOWN
        // focus handler scrolls that off-screen selection back into view before hit-testing (x,y).
        var before = CurrentBounds(element.Target);
        SelectDisplayRowByKeys(reading.ListWindow, rowIndex);

        using var selection = Pattern<IUIAutomationSelectionPattern>(
            list,
            UiAutomationIds.SelectionPatternId,
            UiAutomationIds.SelectionPattern
        );
        using var selectedNow = selection is null ? null : SelectedRow(selection);
        var row = selectedNow is not null ? CurrentBounds(selectedNow.Target) : CurrentBounds(element.Target);

        var dpi = Win32.GetDpiForWindow(reading.ListWindow);
        var scale = dpi == 0 ? 1.0 : dpi / 96.0;
        var x = -1;
        var y = -1;

        if (row is { } at && !double.IsInfinity(at.Y))
        {
            var screenPt = new Point
            {
                X = (int)(at.X + ExpanderOffsetPx(depth) * scale),
                Y = (int)(at.Y + at.Height / 2)
            };

            if (Win32.ScreenToClient(reading.ListWindow, ref screenPt))
            {
                x = screenPt.X;
                y = screenPt.Y;
            }

            else
            {
                x = (int)(at.X - box.X + ExpanderOffsetPx(depth) * scale);
                y = (int)(at.Y - box.Y + at.Height / 2);
            }
        }

        if (Log.VerboseEnabled)
        {
            var moved = before == row ? string.Empty : $" then {row?.ToString() ?? "none"}";
            Log.Verbose(
                $"{Who}: toggle '{expression}' row {rowIndex}: list {box}, row {before?.ToString() ?? "none"}{moved}, {dpi} dpi, click {x},{y}"
            );
        }

        if (row is not { } rect || double.IsInfinity(rect.Y)) return;

        if (x < 0 || y < 0 || x >= box.Width || y >= box.Height) return;

        var point = (nint)((y << 16) | (x & 0xffff));
        Win32.PostMessage(reading.ListWindow, 0x0201, 1, point);
        Win32.PostMessage(reading.ListWindow, 0x0202, 0, point);

        // The rows below an expanded block are read again at once, not a second from now.
        _tail = null;
    }

    public override void Dispose()
    {
        _walker?.Dispose();
        _walker = null;
        base.Dispose();
    }
}
