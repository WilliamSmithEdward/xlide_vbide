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

        /// <summary>Count of reachable ListItem elements that did not parse as variable rows.</summary>
        public int UnparsedReachableCount;

        /// <summary>Whether the initial reachable walk itself exceeded <see cref="MaxTailRows"/> descendants.</summary>
        public bool ReachableOverflowed;

        /// <summary>The reachable rows stopped before the end of the painted list, so rows may follow.</summary>
        public bool Truncated;

        /// <summary>Whether this reading recovered the rows below the block itself.</summary>
        public bool TailRead;

        /// <summary>Whether tail recovery stopped at the row or time budget and emitted a truncation placeholder.</summary>
        public bool TailCapped;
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

    private sealed record CachedTailRow(TRow Row, string Text, string? Identity, int State, string ParentPath);

    private readonly record struct AnchoredRowMeta(string ParentPath, RowMeta Meta);

    private sealed record ToggleTailHint(
        string? Context,
        string PreToggleStructure,
        long Epoch,
        int PreToggleReachable,
        int ToggledRowIndex,
        string ToggledExpression,
        int ToggledDepth,
        List<CachedTailRow> OldTail
    );

    /// <summary>
    /// The rows recovered below an expanded block at the last recovery, the reachable-row
    /// signature they were recovered against, and the session tail epoch (bumped on execution
    /// steps, call-stack frame switches, Immediate evaluations, value edits, watch dialogs, and
    /// break-mode module writes so stationary Break Mode editing never re-polls tail recovery, #638).
    /// </summary>
    private List<CachedTailRow>? _tail;
    private string? _tailFor;
    private long _tailEpoch;
    private int _tailReachable;
    private bool _tailCapped;
    private ToggleTailHint? _toggleHint;
    internal const string TruncatedRowExpression = "More members";
    internal const string TruncatedRowValue = "Not read (time limit)";

    /// <summary>Upper bound on rows recovered below an expanded block (~100+ 20-column SQL rows or 2,000-item 1D arrays, #639).</summary>
    private const int MaxTailRows = 2048;

    /// <summary>Minimum UIA-walked rows always recovered before applying <see cref="MaxTailWalkMs"/> so medium arrays stay deterministic.</summary>
    private const int MinGuaranteedTailRows = 640;

    /// <summary>Wall-clock UIA walk budget (ms) once <see cref="MinGuaranteedTailRows"/> have been read so F8 stepping stays bounded on huge arrays.</summary>
    private const long MaxTailWalkMs = 2500;

    /// <summary>Maximum trailing rows recovered from the end of the list via <c>VK_END</c> when an earlier expanded array overflows.</summary>
    private const int MaxTrailingRows = 64;
    private const int MaxDirectToggleRowIndex = 200_000;
    private const uint WmNull = 0x0000;
    private const uint WmKeyDown = 0x0100;
    private const uint WmKeyUp = 0x0101;
    private const nint VkEnd = 0x23;
    private const nint VkHome = 0x24;
    private const nint VkDown = 0x28;
    private const nint VkDelete = 0x2E;
    private ComHandle<IUIAutomationTreeWalker>? _walker;
    private nint _cachedListWindow;
    private ComHandle<IUIAutomationElement>? _cachedList;
    private ComHandle<IUIAutomationElement>? _cachedContextElement;

    protected GhostTreeReader(nint window, string who) : base(window, who) { }

    public void ClearTailCache()
    {
        _tail = null;
        _tailFor = null;
        _tailEpoch = 0;
        _tailReachable = 0;
        _tailCapped = false;
        _toggleHint = null;
    }

    private void ArmToggleHint(RowsReading preToggleReading, int rowIndex, string expression, int depth)
    {
        if (
            !_tailCapped
            && _tail is { Count: > 0 } oldTail
            && _tailFor is { } oldStructure
            && preToggleReading.Reachable == _tailReachable
            && string.Equals(preToggleReading.Structure, oldStructure, StringComparison.Ordinal)
        )
        {
            _toggleHint = new ToggleTailHint(
                preToggleReading.Context,
                oldStructure,
                _tailEpoch,
                _tailReachable,
                rowIndex,
                expression,
                depth,
                oldTail
            );
        }

        else
        {
            _toggleHint = null;
        }

        _tail = null;
    }

    private void ClearCachedControls()
    {
        _cachedContextElement?.Dispose();
        _cachedContextElement = null;
        _cachedList?.Dispose();
        _cachedList = null;
        _cachedListWindow = 0;
    }

    private ComHandle<IUIAutomationElement>? BorrowOrResolveListElement(nint listWindow)
    {
        if (
            _cachedList is not null
                && (_cachedListWindow == 0 || listWindow == 0 || _cachedListWindow == listWindow)
                && (_cachedListWindow == 0 || Win32.IsWindow(_cachedListWindow))
        )
        {
            return ComHandle<IUIAutomationElement>.Borrow(_cachedList.Pointer);
        }

        if (
            listWindow != 0
            && Win32.IsWindow(listWindow)
            && Automation is { } automation
            && automation.ElementFromHandle(listWindow, out var pointer) >= 0
            && pointer != 0
        )
        {
            _cachedList?.Dispose();
            _cachedList = ComHandle<IUIAutomationElement>.Own(pointer);
            _cachedListWindow = listWindow;
            return _cachedList is null ? null : ComHandle<IUIAutomationElement>.Borrow(_cachedList.Pointer);
        }

        return null;
    }

    protected abstract bool HasResolvedHeaders { get; }
    protected virtual bool NeedsExtraContext => false;

    protected virtual bool WantExtraControlType(int controlType) => false;

    protected virtual bool OnExtraElement(RowsReading reading, WalkedElement element) => false;

    protected virtual bool MatchesRowTarget(TRow row, string expression, string? context) =>
        string.Equals(DescribeRow(row).Expression, expression, StringComparison.Ordinal);

    protected abstract void UpdateHeaders(IReadOnlyList<string>? headerNames);

    protected abstract TRow? ParseRowText(string text);

    protected abstract RowMeta DescribeRow(TRow row);

    protected abstract TRow WithDepth(TRow row, int depth);

    protected abstract TRow WithExpandState(TRow row, bool expandable, bool expanded);

    protected abstract TRow WithNativeIndex(TRow row, int? nativeIndex);

    protected abstract TRow CreateTruncationPlaceholder(int depth);

    /// <summary>
    /// Horizontal offset (in 96-DPI pixels) from a row's left edge to the center of its expander
    /// box when falling back to a synthetic Win32 click.
    /// </summary>
    protected virtual int ExpanderOffsetPx(int depth) => 6 + Math.Clamp(depth, 0, 10) * 14;

    protected (string? Context, List<TRow> Rows)? ReadTree(long tailEpoch = 0, Func<bool>? shouldCancel = null)
    {
        var hint = _toggleHint;
        _toggleHint = null;

        if (hint is not null && hint.Epoch != tailEpoch)
        {
            hint = null;
        }

        bool TailDue(string structure) => _tail is null || structure != _tailFor || tailEpoch != _tailEpoch;

        if (ReadAll(tailDue: TailDue, needLive: false, shouldCancel: shouldCancel, toggleHint: hint) is not { } reading)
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
                var allParentPaths = BuildParentPaths(reading.Rows);
                var tailList = new List<CachedTailRow>(Math.Max(0, reading.Rows.Count - reading.Reachable));

                for (var idx = reading.Reachable; idx < reading.Rows.Count; idx++)
                {
                    var walkedRow = reading.Rows[idx];
                    tailList.Add(
                        new CachedTailRow(
                            walkedRow.Row,
                            walkedRow.Text,
                            walkedRow.Identity,
                            walkedRow.State,
                            allParentPaths[idx]
                        )
                    );
                }

                _tail = tailList;
                _tailFor = reading.Structure;
                _tailEpoch = tailEpoch;
                _tailReachable = reading.Reachable;
                _tailCapped = reading.TailCapped;
            }

            else if (reading.Truncated)
            {
                if (_tail is not null)
                {
                    rows.AddRange(_tail.Select(row => row.Row));
                }
            }

            else
            {
                _tail = null;
                _tailFor = null;
                _tailEpoch = tailEpoch;
                _tailReachable = 0;
                _tailCapped = false;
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

    private RowsReading? ReadAll(
        Func<string, bool> tailDue,
        bool needLive = false,
        Func<bool>? shouldCancel = null,
        ToggleTailHint? toggleHint = null
    )
    {
        var reading = new RowsReading();
        List<string>? headerNames = null;
        List<(string Text, string? Identity, int State, ComHandle<IUIAutomationElement>? Element)>? rawItems = null;
        var totalListChildren = 0;

        if (_cachedListWindow != 0 && !Win32.IsWindow(_cachedListWindow))
        {
            ClearCachedControls();
        }

        var canUseDirectListWalk = HasResolvedHeaders
            && _cachedList is not null && (!NeedsExtraContext || _cachedContextElement is not null);
        var usedDirectListWalk = false;
        var walked = false;

        if (canUseDirectListWalk && _cachedList is { } cachedList)
        {
            usedDirectListWalk = true;
            reading.ListWindow = _cachedListWindow;

            if (needLive)
            {
                reading.List = ComHandle<IUIAutomationElement>.Borrow(cachedList.Pointer);
            }

            walked = TryReadListChildren(
                cachedList.Target,
                _cachedContextElement?.Target,
                type => type == UiAutomationIds.ListItemControl || WantExtraControlType(type),
                element =>
                {
                    if (element.ControlType == UiAutomationIds.ListItemControl)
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

                    else
                    {
                        _ = OnExtraElement(reading, element);
                    }
                },
                live: needLive,
                shouldCancel: shouldCancel,
                maxChildren: MaxTailRows + MaxTrailingRows,
                onTotalChildren: total => totalListChildren = total
            );

            // If VBE recreated a child control or the cached context element lost its text while
            // rows exist, invalidate cached controls and fall through to a full discovery walk.
            if (
                !walked
                || (NeedsExtraContext
                    && string.IsNullOrEmpty(reading.Context)
                    && rawItems is { Count: > 0 }
                    && rawItems.Any(item => ParseRowText(item.Text) is not null))
            )
            {
                if (rawItems is not null)
                {
                    foreach (var item in rawItems) item.Element?.Dispose();

                    rawItems = null;
                }

                reading.List?.Dispose();
                reading.List = null;
                reading.Context = null;
                ClearCachedControls();
                usedDirectListWalk = false;
                walked = false;
            }
        }

        if (!usedDirectListWalk)
        {
            var captureControls = !HasResolvedHeaders
                || _cachedList is null || (NeedsExtraContext && _cachedContextElement is null);
            var walkLive = needLive || captureControls;

            walked = TryWalk(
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
                        totalListChildren++;

                        if ((rawItems?.Count ?? 0) < MaxTailRows + MaxTrailingRows)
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
                    }

                    else if (element.ControlType == UiAutomationIds.ListControl)
                    {
                        if (reading.ListWindow == 0)
                        {
                            reading.ListWindow = element.Window;
                        }

                        if (walkLive && _cachedList is null && element.Element != 0)
                        {
                            _cachedList = ComHandle<IUIAutomationElement>.Borrow(element.Element);
                            _cachedListWindow = element.Window;
                        }

                        if (needLive && reading.List is null)
                        {
                            reading.List = ComHandle<IUIAutomationElement>.Borrow(element.Element);
                        }
                    }

                    else if (OnExtraElement(reading, element) && walkLive && element.Element != 0)
                    {
                        _cachedContextElement?.Dispose();
                        _cachedContextElement = ComHandle<IUIAutomationElement>.Borrow(element.Element);
                    }
                },
                live: walkLive,
                descendRows: false,
                shouldCancel: shouldCancel
            );
        }

        if (!walked || shouldCancel?.Invoke() == true)
        {
            if (rawItems is not null)
            {
                foreach (var item in rawItems) item.Element?.Dispose();
            }

            reading.Dispose();
            return null;
        }

        if (!usedDirectListWalk)
        {
            // Resolve live headers AFTER the full walk so UIA tree order never causes first-poll
            // list items to be parsed before headers arrive (#545).
            UpdateHeaders(headerNames);
        }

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
                    reading.UnparsedReachableCount++;
                    item.Element?.Dispose();
                }
            }
        }

        try
        {
            var descendantCount = 0;
            var trimStart = -1;

            for (var i = 0; i < reading.Rows.Count; i++)
            {
                var rowDepth = i == 0 ? 0 : ChainDepth(reading.Rows[i - 1]);

                if (rowDepth > 0)
                {
                    if (descendantCount >= MaxTailRows)
                    {
                        trimStart = i;
                        break;
                    }

                    descendantCount++;
                }

                Place(reading, i, rowDepth);
            }

            if (trimStart >= 0)
            {
                for (var i = trimStart; i < reading.Rows.Count; i++)
                {
                    reading.Rows[i].Element?.Dispose();
                }

                reading.Rows.RemoveRange(trimStart, reading.Rows.Count - trimStart);
                reading.ReachableOverflowed = true;
            }

            reading.Structure = $"{reading.Context ?? string.Empty}\ntotal={Math.Max(totalListChildren, reading.RawItemCount)}\n"
                + string.Join('\n', reading.Rows.Select(row => $"{row.Identity} {row.State} {row.Text}"));

            reading.Reachable = reading.Rows.Count;
            var lastDepth = reading.Rows.Count > 0 ? DescribeRow(reading.Rows[^1].Row).Depth : 0;
            var lastState = reading.Rows.Count > 0 ? reading.Rows[^1].State : -1;
            reading.Truncated = reading.ReachableOverflowed
                || LocalsNestingResolver.IsReadingTruncated(reading.Rows.Count, lastDepth, lastState);

            if (reading.Truncated && tailDue(reading.Structure) && shouldCancel?.Invoke() != true)
            {
                reading.List ??= BorrowOrResolveListElement(reading.ListWindow);

                if (reading.List is null && !needLive)
                {
                    reading.Dispose();
                    return ReadAll(tailDue, needLive: true, shouldCancel: shouldCancel, toggleHint: toggleHint);
                }

                RecoverTail(reading, retainElements: needLive, shouldCancel: shouldCancel, toggleHint: toggleHint);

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

        if (LocalsNestingResolver.TryResolveArrayChildDepth(path, reading.Reachable, expression, out var arrayDepth))
        {
            return arrayDepth;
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

            // Drain VBE7's Win32 message queue every 1,000 key pairs (2,000 messages) so deep
            // direct jumps never approach Windows' 10,000-message USERPostMessageLimit (#639).
            if ((i + 1) % 1000 == 0 && i + 1 < count)
            {
                _ = Win32.SendMessageTimeout(window, WmNull, 0, 0, Win32.SmtoBlock | Win32.SmtoAbortIfHung, 50, out _);
            }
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

    private ComHandle<IUIAutomationElement>? TryReuseToggledSelection(
        ComHandle<IUIAutomationSelectionPattern> selection,
        RowsReading reading,
        string expectedExpression
    )
    {
        var candidate = SelectedRow(selection);

        if (candidate is null || ElementRequest == 0)
        {
            candidate?.Dispose();
            return null;
        }

        if (candidate.Target.BuildUpdatedCache(ElementRequest, out var cachedPointer) >= 0 && cachedPointer != 0)
        {
            using var cached = ComHandle<IUIAutomationElement>.Own(cachedPointer);

            if (
                cached is not null
                    && Describe(cached.Pointer, 0) is { Identity: not null } found
                    && !reading.Seen.Contains(found.Identity)
                    && ParseRowText(found.Text) is { } parsed
                    && string.Equals(DescribeRow(parsed).Expression, expectedExpression, StringComparison.Ordinal)
            )
            {
                return candidate;
            }
        }

        candidate.Dispose();
        return null;
    }

    private void ResetReadingToReachable(RowsReading reading)
    {
        for (var i = reading.Reachable; i < reading.Rows.Count; i++)
        {
            reading.Rows[i].Element?.Dispose();
        }

        if (reading.Rows.Count > reading.Reachable)
        {
            reading.Rows.RemoveRange(reading.Reachable, reading.Rows.Count - reading.Reachable);
        }

        reading.Seen.Clear();
        reading.Path.Clear();
        reading.Counts.Clear();

        for (var i = 0; i < reading.Reachable; i++)
        {
            Place(reading, i, i == 0 ? 0 : ChainDepth(reading.Rows[i - 1]));
        }
    }

    private string[] BuildParentPaths(IReadOnlyList<WalkedRow> rows)
    {
        var result = new string[rows.Count];
        var pathStack = new List<string>();

        for (var i = 0; i < rows.Count; i++)
        {
            var meta = DescribeRow(rows[i].Row);
            var depth = Math.Max(0, meta.Depth);

            if (pathStack.Count > depth)
            {
                pathStack.RemoveRange(depth, pathStack.Count - depth);
            }

            while (pathStack.Count < depth)
            {
                pathStack.Add(string.Empty);
            }

            result[i] = depth == 0 ? string.Empty : string.Join('\0', pathStack);
            pathStack.Add(meta.Expression);
        }

        return result;
    }

    private string ParentPathAt(IReadOnlyList<WalkedRow> rows, int targetIndex)
    {
        if (targetIndex <= 0 || targetIndex >= rows.Count)
        {
            return string.Empty;
        }

        var targetDepth = DescribeRow(rows[targetIndex].Row).Depth;

        if (targetDepth <= 0)
        {
            return string.Empty;
        }

        var ancestors = new string[targetDepth];
        var needDepth = targetDepth - 1;

        for (var i = targetIndex - 1; i >= 0 && needDepth >= 0; i--)
        {
            var meta = DescribeRow(rows[i].Row);

            if (meta.Depth == needDepth)
            {
                ancestors[needDepth] = meta.Expression;
                needDepth--;
            }
        }

        return string.Join('\0', ancestors);
    }

    private Dictionary<(AnchoredRowMeta First, AnchoredRowMeta Second), int> BuildUniqueSuffixAnchors(
        IReadOnlyList<CachedTailRow> oldTail,
        int oldSuffixStart
    )
    {
        var anchors = new Dictionary<(AnchoredRowMeta First, AnchoredRowMeta Second), int>();

        if (oldSuffixStart + 2 >= oldTail.Count)
        {
            return anchors;
        }

        for (var i = 0; i < oldTail.Count - 1; i++)
        {
            var first = new AnchoredRowMeta(oldTail[i].ParentPath, DescribeRow(oldTail[i].Row));
            var second = new AnchoredRowMeta(oldTail[i + 1].ParentPath, DescribeRow(oldTail[i + 1].Row));
            var pair = (first, second);

            if (i < oldSuffixStart || i + 2 >= oldTail.Count)
            {
                anchors[pair] = -1;
            }

            else if (!anchors.TryAdd(pair, i))
            {
                anchors[pair] = -1;
            }
        }

        return anchors;
    }

    private bool TrySpliceUniqueSuffix(
        RowsReading reading,
        ToggleTailHint hint,
        int exitedToggledSubtreeAtIndex,
        Dictionary<(AnchoredRowMeta First, AnchoredRowMeta Second), int> uniqueSuffixAnchors,
        ref int recovered
    )
    {
        if (
            exitedToggledSubtreeAtIndex < 0
            || uniqueSuffixAnchors.Count == 0
            || reading.Rows.Count < Math.Max(2, exitedToggledSubtreeAtIndex + 2)
            || reading.Rows.Count < Math.Max(2, hint.ToggledRowIndex + 3)
        )
        {
            return false;
        }

        var firstIdx = reading.Rows.Count - 2;
        var secondIdx = reading.Rows.Count - 1;
        var pair = (
            new AnchoredRowMeta(ParentPathAt(reading.Rows, firstIdx), DescribeRow(reading.Rows[firstIdx].Row)),
            new AnchoredRowMeta(ParentPathAt(reading.Rows, secondIdx), DescribeRow(reading.Rows[secondIdx].Row))
        );

        if (!uniqueSuffixAnchors.TryGetValue(pair, out var matchIndex) || matchIndex < 0)
        {
            return false;
        }

        for (var s = matchIndex + 2; s < hint.OldTail.Count && recovered < MaxTailRows; s++)
        {
            var tailEntry = hint.OldTail[s];
            var tailDepth = DescribeRow(tailEntry.Row).Depth;
            reading.Rows.Add(new WalkedRow(tailEntry.Row, tailEntry.Text, null, tailEntry.State, null));
            Place(reading, reading.Rows.Count - 1, tailDepth);
            recovered++;
        }

        return true;
    }

    /// <summary>
    /// Recovers rows below an expanded block without calling <c>SelectionItemPattern.Select()</c>
    /// or posting <c>WM_LBUTTONDOWN</c> (both of which steal Win32 focus and foreground onto the
    /// off-screen ghost palette, causing caret blinking and lost keystrokes while editing in Break
    /// Mode, #638). When <paramref name="toggleHint"/> comes from an expand/collapse at the exact
    /// same stationary Break Mode epoch (#639), replays unchanged tail rows above the toggled row
    /// (verifying the live boundary row in UIA) and splices unchanged suffix rows after verifying
    /// two consecutive post-subtree UIA anchor rows so per-click cost stays O(delta) instead of O(N).
    /// </summary>
    private void RecoverTail(
        RowsReading reading,
        bool retainElements = false,
        Func<bool>? shouldCancel = null,
        ToggleTailHint? toggleHint = null
    )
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

        var activeHint = !retainElements
            && toggleHint is not null
            && string.Equals(
                reading.Context ?? string.Empty,
                toggleHint.Context ?? string.Empty,
                StringComparison.Ordinal
            )
            ? toggleHint
            : null;

        var prefixCount = 0;
        var verifyPrefixBoundary = false;

        if (
            activeHint is not null
                && activeHint.ToggledRowIndex > reading.Reachable
                && string.Equals(reading.Structure, activeHint.PreToggleStructure, StringComparison.Ordinal)
        )
        {
            prefixCount = Math.Min(activeHint.OldTail.Count, activeHint.ToggledRowIndex - reading.Reachable);

            for (var p = 0; p < prefixCount; p++)
            {
                var entry = activeHint.OldTail[p];
                var entryDepth = DescribeRow(entry.Row).Depth;
                reading.Rows.Add(new WalkedRow(entry.Row, entry.Text, entry.Identity, entry.State, null));
                Place(reading, reading.Rows.Count - 1, entryDepth);
            }

            verifyPrefixBoundary = prefixCount > 0;
        }

        Dictionary<(AnchoredRowMeta First, AnchoredRowMeta Second), int>? uniqueSuffixAnchors = null;

        if (activeHint is not null)
        {
            var oldSuffixStart = Math.Max(0, activeHint.ToggledRowIndex + 1 - activeHint.PreToggleReachable);

            while (
                oldSuffixStart < activeHint.OldTail.Count
                && DescribeRow(activeHint.OldTail[oldSuffixStart].Row).Depth > activeHint.ToggledDepth
            )
            {
                oldSuffixStart++;
            }

            if (oldSuffixStart + 2 < activeHint.OldTail.Count)
            {
                uniqueSuffixAnchors = BuildUniqueSuffixAnchors(activeHint.OldTail, oldSuffixStart);
            }
        }

        var passedToggledRow = activeHint is not null && activeHint.ToggledRowIndex < reading.Reachable;
        var exitedToggledSubtreeAtIndex = -1;

        if (passedToggledRow && activeHint is not null)
        {
            for (var rIdx = activeHint.ToggledRowIndex + 1; rIdx < reading.Rows.Count; rIdx++)
            {
                if (DescribeRow(reading.Rows[rIdx].Row).Depth <= activeHint.ToggledDepth)
                {
                    exitedToggledSubtreeAtIndex = rIdx;
                    break;
                }
            }
        }

        var recovered = prefixCount;

        // When a top row (inside Reachable) collapses, its following rows move up into Reachable,
        // so the end of reading.Rows may already match a unique 2-row anchor inside OldTail before
        // posting a single key message (#639).
        if (
            passedToggledRow
            && exitedToggledSubtreeAtIndex >= 0
            && activeHint is not null
                && uniqueSuffixAnchors is { Count: > 0 }
                && TrySpliceUniqueSuffix(
                    reading,
                    activeHint,
                    exitedToggledSubtreeAtIndex,
                    uniqueSuffixAnchors,
                    ref recovered
                )
        )
        {
            Log.Verbose($"{Who}: spliced {recovered} tail row(s) directly from reachable suffix anchor");
            return;
        }

        var restore = scroll is not null && scroll.Target.GetCurrentVerticalScrollPercent(out var percent) >= 0
            ? percent
            : (double?)null;

        if (reading.ReachableOverflowed && !retainElements)
        {
            try
            {
                AppendCappedPlaceholderAndTrailingRows(reading, selection, walker, shouldCancel, ref recovered);
            }

            catch (Exception ex)
            {
                Log.Verbose($"{Who}: recovering trailing rows after reachable cap stopped: {ex.Message}");
            }

            finally
            {
                if (restore is { } back && scroll is not null && shouldCancel?.Invoke() != true)
                {
                    _ = scroll.Target.SetScrollPercent(UiAutomationIds.NoScroll, back);
                }
            }

            return;
        }

        var firstStep = true;
        var pendingDownSteps = Math.Max(1, reading.Reachable + reading.UnparsedReachableCount + prefixCount);
        string? lastSelectedIdentity = null;
        var seenNudges = 0;
        var splicedSuffix = false;
        var stoppedByCap = false;
        var uiWalkedRows = 0;
        var walkStartedMs = Environment.TickCount64;

        try
        {
            while (!splicedSuffix && !stoppedByCap && shouldCancel?.Invoke() != true)
            {
                ComHandle<IUIAutomationElement>? selected;

                if (firstStep)
                {
                    firstStep = false;
                    selected = verifyPrefixBoundary && activeHint is not null
                        ? TryReuseToggledSelection(selection, reading, activeHint.ToggledExpression)
                        : null;

                    if (selected is null)
                    {
                        SelectDisplayRowByKeys(reading.ListWindow, pendingDownSteps);
                        selected = shouldCancel?.Invoke() == true ? null : SelectedRow(selection);
                    }
                }

                else
                {
                    PostKey(reading.ListWindow, VkDown, Math.Max(1, pendingDownSteps));
                    selected = shouldCancel?.Invoke() == true ? null : SelectedRow(selection);
                }

                if (shouldCancel?.Invoke() == true)
                {
                    selected?.Dispose();
                    break;
                }

                using var ownedSelected = selected;

                if (ownedSelected is null)
                {
                    if (verifyPrefixBoundary)
                    {
                        ResetReadingToReachable(reading);
                        activeHint = null;
                        uniqueSuffixAnchors = null;
                        verifyPrefixBoundary = false;
                        passedToggledRow = false;
                        recovered = 0;
                        uiWalkedRows = 0;
                        firstStep = true;
                        pendingDownSteps = Math.Max(1, reading.Reachable + reading.UnparsedReachableCount);
                        lastSelectedIdentity = null;
                        continue;
                    }

                    Log.Verbose($"{Who}: tail stop: no selected row after key step");
                    break;
                }

                if (
                    shouldCancel?.Invoke() == true
                    || ownedSelected.Target.BuildUpdatedCache(ElementRequest, out var currentPointer) < 0
                    || currentPointer == 0
                )
                {
                    break;
                }

                var current = ComHandle<IUIAutomationElement>.Own(currentPointer);
                var before = reading.Rows.Count;
                var restartFullWalk = false;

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
                        if (verifyPrefixBoundary)
                        {
                            restartFullWalk = true;
                        }

                        else if (seenNudges < 2)
                        {
                            seenNudges++;
                            pendingDownSteps = 1;
                            continue;
                        }

                        else
                        {
                            Log.Verbose($"{Who}: tail stop: already seen {selectedIdentity}");
                            break;
                        }
                    }

                    seenNudges = 0;

                    while (!restartFullWalk && current is not null && shouldCancel?.Invoke() != true)
                    {
                        // A chain is taken only while it runs to the next row on screen.
                        var first = reading.Rows.Count == before;
                        var found = first ? initialFound : Describe(current.Pointer, 0);

                        if (found is null || found.Value.Identity is null)
                        {
                            if (verifyPrefixBoundary)
                            {
                                restartFullWalk = true;
                                break;
                            }

                            Log.Verbose($"{Who}: tail stop: unreadable element (first={first})");
                            break;
                        }

                        if (reading.Seen.Contains(found.Value.Identity))
                        {
                            if (verifyPrefixBoundary)
                            {
                                restartFullWalk = true;
                                break;
                            }

                            Log.Verbose(
                                $"{Who}: tail stop: already seen {found.Value.Identity} '{found.Value.Text}' (first={first})"
                            );
                            break;
                        }

                        if (ParseRowText(found.Value.Text) is not { } parsed)
                        {
                            if (verifyPrefixBoundary)
                            {
                                restartFullWalk = true;
                                break;
                            }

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

                        var parsedMeta = DescribeRow(parsed);
                        var depth = RecoveredDepth(
                            reading,
                            current,
                            parsedMeta.Expression,
                            isChainContinuation: !first
                        );

                        if (verifyPrefixBoundary)
                        {
                            if (
                                activeHint is null
                                    || depth != activeHint.ToggledDepth
                                    || !string.Equals(
                                        parsedMeta.Expression,
                                        activeHint.ToggledExpression,
                                        StringComparison.Ordinal
                                    )
                            )
                            {
                                restartFullWalk = true;
                                break;
                            }

                            verifyPrefixBoundary = false;
                        }

                        // Cap huge expanded containers (only on depth >= 1 descendant rows, never on
                        // top-level depth 0 variables) so UIA walks stay bounded and never falsely
                        // nest a collapsed top-level variable above a synthetic placeholder (#639).
                        if (
                            !retainElements
                            && depth > 0
                            && (recovered >= MaxTailRows
                                || (uiWalkedRows >= MinGuaranteedTailRows
                                    && Environment.TickCount64 - walkStartedMs >= MaxTailWalkMs))
                        )
                        {
                            stoppedByCap = true;
                            break;
                        }

                        var owned = current;
                        current = null;
                        ComHandle<IUIAutomationElement>? next = null;

                        if (shouldCancel?.Invoke() != true)
                        {
                            next = walker.Target.GetNextSiblingElementBuildCache(
                                owned.Pointer,
                                ElementRequest,
                                out var nextPointer
                            )
                                >= 0
                                ? ComHandle<IUIAutomationElement>.Own(nextPointer)
                                : null;
                        }

                        if (retainElements)
                        {
                            reading.Rows.Add(
                                new WalkedRow(parsed, found.Value.Text, found.Value.Identity, found.Value.State, owned)
                            );
                        }

                        else
                        {
                            owned.Dispose();
                            reading.Rows.Add(
                                new WalkedRow(parsed, found.Value.Text, found.Value.Identity, found.Value.State, null)
                            );
                        }

                        var placedIndex = reading.Rows.Count - 1;
                        Place(reading, placedIndex, depth);
                        recovered++;
                        uiWalkedRows++;

                        if (activeHint is not null)
                        {
                            if (placedIndex == activeHint.ToggledRowIndex)
                            {
                                passedToggledRow = true;
                            }

                            else if (
                                passedToggledRow && exitedToggledSubtreeAtIndex < 0 && depth <= activeHint.ToggledDepth
                            )
                            {
                                exitedToggledSubtreeAtIndex = placedIndex;
                            }
                        }

                        if (
                            passedToggledRow
                            && exitedToggledSubtreeAtIndex >= 0
                            && activeHint is not null
                                && uniqueSuffixAnchors is { Count: > 0 }
                                && reading.Rows.Count >= reading.Reachable + 2
                                && TrySpliceUniqueSuffix(
                                    reading,
                                    activeHint,
                                    exitedToggledSubtreeAtIndex,
                                    uniqueSuffixAnchors,
                                    ref recovered
                                )
                        )
                        {
                            next?.Dispose();
                            next = null;
                            splicedSuffix = true;
                            break;
                        }

                        current = next;
                    }
                }

                finally
                {
                    current?.Dispose();
                }

                if (restartFullWalk)
                {
                    ResetReadingToReachable(reading);
                    activeHint = null;
                    uniqueSuffixAnchors = null;
                    verifyPrefixBoundary = false;
                    passedToggledRow = false;
                    exitedToggledSubtreeAtIndex = -1;
                    recovered = 0;
                    uiWalkedRows = 0;
                    firstStep = true;
                    pendingDownSteps = Math.Max(1, reading.Reachable + reading.UnparsedReachableCount);
                    lastSelectedIdentity = null;
                    seenNudges = 0;
                    continue;
                }

                if (splicedSuffix || stoppedByCap)
                {
                    break;
                }

                var added = reading.Rows.Count - before;

                if (added <= 0)
                {
                    break;
                }

                pendingDownSteps = added;
            }

            if (stoppedByCap && shouldCancel?.Invoke() != true)
            {
                AppendCappedPlaceholderAndTrailingRows(reading, selection, walker, shouldCancel, ref recovered);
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

    /// <summary>
    /// Appends the localized <c>"More members"</c> truncation placeholder when an expanded
    /// container exceeds <see cref="MaxTailRows"/> or <see cref="MaxTailWalkMs"/>, and probes from
    /// the bottom of VBE7's list via <c>VK_END</c> + <c>GetPreviousSiblingElementBuildCache</c> so
    /// trailing top-level variables declared below a huge array stay visible and interactive (#639).
    /// </summary>
    private void AppendCappedPlaceholderAndTrailingRows(
        RowsReading reading,
        ComHandle<IUIAutomationSelectionPattern> selection,
        ComHandle<IUIAutomationTreeWalker> walker,
        Func<bool>? shouldCancel,
        ref int recovered
    )
    {
        if (reading.Rows.Count == 0 || ElementRequest == 0)
        {
            return;
        }

        var lastForwardDepth = Math.Max(1, DescribeRow(reading.Rows[^1].Row).Depth);
        var lastForwardDisplayIdx = DisplayIndex(reading.Rows[^1].Identity);
        var cappedRoot = reading.Path.Count > 0 ? reading.Path[0] : (Row: -1, Place: -1);
        var cappedRootExpression = cappedRoot.Row >= 0 && cappedRoot.Row < reading.Rows.Count
            ? DescribeRow(reading.Rows[cappedRoot.Row].Row).Expression.Trim()
            : string.Empty;
        var cappedRootPlace = cappedRoot.Place;
        var rawReachableOffset = reading.UnparsedReachableCount;

        var reversedTrailing =
            new List<(
                TRow Row,
                string Text,
                string Identity,
                int State,
                bool ParentIsListItem,
                int? ParentPlace,
                int? DisplayIdx
            )>();

        PostKey(reading.ListWindow, VkEnd);
        using var endSelected = shouldCancel?.Invoke() == true ? null : SelectedRow(selection);

        if (
            endSelected is not null && shouldCancel?.Invoke() != true
            && endSelected.Target.BuildUpdatedCache(ElementRequest, out var endPointer) >= 0
            && endPointer != 0
        )
        {
            var cursor = ComHandle<IUIAutomationElement>.Own(endPointer);

            try
            {
                while (cursor is not null && reversedTrailing.Count < MaxTrailingRows && shouldCancel?.Invoke() != true)
                {
                    var found = Describe(cursor.Pointer, 0);

                    if (
                        found is null
                            || found.Value.Identity is null
                            || reading.Seen.Contains(found.Value.Identity)
                            || ParseRowText(found.Value.Text) is not { } parsed
                    )
                    {
                        break;
                    }

                    var meta = DescribeRow(parsed);
                    var parentIsListItem = false;
                    int? parentPlace = null;

                    if (
                        walker.Target.GetParentElementBuildCache(cursor.Pointer, ElementRequest, out var parentPointer)
                            >= 0
                        && parentPointer != 0
                    )
                    {
                        using var parent = ComHandle<IUIAutomationElement>.Own(parentPointer);

                        if (parent is not null)
                        {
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

                    // Stop as soon as the backward walk reaches an indexed child element of the capped array
                    // (avoiding false positives on a separate top-level Watch row such as `arr(1)`).
                    if (
                        parentIsListItem
                        && cappedRootExpression.Length > 0
                        && meta.Expression.Length > cappedRootExpression.Length + 1
                        && meta.Expression.StartsWith(cappedRootExpression, StringComparison.OrdinalIgnoreCase)
                        && meta.Expression[cappedRootExpression.Length] == '('
                    )
                    {
                        break;
                    }

                    // Stop if this row is still inside the capped root container (for example a large
                    // Collection/object).
                    if (
                        parentIsListItem
                        && cappedRootPlace >= 0
                        && (parentPlace is null || parentPlace <= cappedRootPlace)
                    )
                    {
                        break;
                    }

                    var displayIdx = DisplayIndex(found.Value.Identity);

                    if (
                        reversedTrailing.Count > 0
                        && reversedTrailing[^1].DisplayIdx is { } nextBelowIdx
                        && displayIdx is { } currentIdx
                        && currentIdx + 1 != nextBelowIdx
                    )
                    {
                        break;
                    }

                    var prev = reversedTrailing.Count + 1 < MaxTrailingRows && shouldCancel?.Invoke() != true
                        && walker.Target.GetPreviousSiblingElementBuildCache(
                            cursor.Pointer,
                            ElementRequest,
                            out var prevPointer
                        )
                            >= 0
                        ? ComHandle<IUIAutomationElement>.Own(prevPointer)
                        : null;

                    cursor.Dispose();
                    cursor = prev;

                    reversedTrailing.Add(
                        (
                            parsed,
                            found.Value.Text,
                            found.Value.Identity,
                            found.Value.State,
                            parentIsListItem,
                            parentPlace,
                            displayIdx
                        )
                    );
                }
            }

            finally
            {
                cursor?.Dispose();
            }
        }

        // If the backward walk met the forward walk without skipping any rows, place them directly without a
        // placeholder.
        var contiguousWithForward = reversedTrailing.Count > 0
            && lastForwardDisplayIdx is { } lastFwd
            && reversedTrailing[^1].DisplayIdx == lastFwd + 1;

        if (!contiguousWithForward)
        {
            while (reversedTrailing.Count > 0 && reversedTrailing[^1].ParentIsListItem)
            {
                reversedTrailing.RemoveAt(reversedTrailing.Count - 1);
            }

            var placeholder = CreateTruncationPlaceholder(lastForwardDepth);
            reading.Rows.Add(new WalkedRow(placeholder, string.Empty, null, -1, null));
            Place(reading, reading.Rows.Count - 1, lastForwardDepth);
            reading.TailCapped = true;
            recovered++;
        }

        for (var t = reversedTrailing.Count - 1; t >= 0; t--)
        {
            var entry = reversedTrailing[t];
            var path = new LocalsNestingResolver.PathEntry[reading.Path.Count];

            for (var p = 0; p < reading.Path.Count; p++)
            {
                var (rowIdx, at) = reading.Path[p];
                var candidate = reading.Rows[rowIdx];
                var candidateMeta = DescribeRow(candidate.Row);
                path[p] = new LocalsNestingResolver.PathEntry(
                    rowIdx,
                    at,
                    candidateMeta.Expression,
                    candidateMeta.Value,
                    candidate.State
                );
            }

            var prevRow = reading.Rows[^1];
            var prevDepth = DescribeRow(prevRow.Row).Depth;
            var entryExpr = DescribeRow(entry.Row).Expression;
            var trailDepth = !entry.ParentIsListItem
                ? 0
                : LocalsNestingResolver.ResolveRecoveredDepth(
                    path,
                    reading.Reachable,
                    entryExpr,
                    parentAvailable: true,
                    parentIsListItem: true,
                    parentPlace: entry.ParentPlace,
                    isChainContinuation: true,
                    previousDepth: prevDepth,
                    previousState: prevRow.State
                );

            // If another expanded top-level block was skipped above this trailing top-level variable,
            // align Counts[0] to its child's reported parentPlace so nested trailing fields resolve cleanly.
            if (
                trailDepth == 0
                && t > 0
                && reversedTrailing[t - 1].ParentIsListItem
                && reversedTrailing[t - 1].ParentPlace is { } childReportedPlace
                && reading.Counts.Count > 0
                && childReportedPlace > reading.Counts[0]
            )
            {
                reading.Counts[0] = childReportedPlace;
            }

            var taggedRow = !contiguousWithForward && entry.DisplayIdx is { } dIdx
                ? WithNativeIndex(entry.Row, Math.Max(0, dIdx - rawReachableOffset))
                : entry.Row;
            reading.Rows.Add(new WalkedRow(taggedRow, entry.Text, entry.Identity, entry.State, null));
            Place(reading, reading.Rows.Count - 1, trailDepth);
            recovered++;
        }

        Log.Verbose(
            $"{Who}: tail capped at {recovered} row(s) (placeholder={!contiguousWithForward}, trailing={reversedTrailing.Count})"
        );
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

    private bool TryPostExpanderClick(
        nint listWindow,
        (double X, double Y, double Width, double Height) box,
        (double X, double Y, double Width, double Height)? row,
        int depth,
        string expression,
        int rowIndex,
        (double X, double Y, double Width, double Height)? beforeBounds
    )
    {
        var dpi = Win32.GetDpiForWindow(listWindow);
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

            if (Win32.ScreenToClient(listWindow, ref screenPt))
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
            var moved = beforeBounds == row ? string.Empty : $" then {row?.ToString() ?? "none"}";
            Log.Verbose(
                $"{Who}: toggle '{expression}' row {rowIndex}: list {box}, row {beforeBounds?.ToString() ?? "none"}{moved}, {dpi} dpi, click {x},{y}"
            );
        }

        if (row is not { } rect || double.IsInfinity(rect.Y)) return false;

        if (x < 0 || y < 0 || x >= box.Width || y >= box.Height) return false;

        var point = (nint)((y << 16) | (x & 0xffff));
        Win32.PostMessage(listWindow, 0x0201, 1, point);
        Win32.PostMessage(listWindow, 0x0202, 0, point);
        return true;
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
            RecoverTail(reading, retainElements: false, shouldCancel: shouldCancel);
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
        var displayRowIndex = DisplayIndex(targetRow.Identity) ?? (targetIndex + reading.UnparsedReachableCount);
        SelectDisplayRowByKeys(reading.ListWindow, displayRowIndex);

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
    /// state transition before returning; for rows in the off-screen tail, jumps directly to
    /// <paramref name="rowIndex"/> in O(1) UIA calls without walking preceding tail rows (#639),
    /// falling back to full tail recovery only if the display index did not match.
    /// </summary>
    public void Toggle(int rowIndex, string expression, int depth, Func<bool>? shouldCancel = null)
    {
        if (rowIndex < 0 || rowIndex > MaxDirectToggleRowIndex || shouldCancel?.Invoke() == true) return;

        using var reading = ReadAll(tailDue: _ => false, needLive: true, shouldCancel: shouldCancel);

        if (reading is null || shouldCancel?.Invoke() == true) return;

        reading.List ??= BorrowOrResolveListElement(reading.ListWindow);

        // Fast O(1) direct jump for rows in the off-screen tail (#639): avoids running a full
        // RecoverTail walk over hundreds of preceding rows before clicking the target expander.
        if (
            rowIndex >= reading.Rows.Count
            && reading.Truncated
            && reading.List is { } directList
            && reading.ListWindow != 0
            && CurrentBounds(directList.Target) is { } directBox
        )
        {
            using var directSelection = Pattern<IUIAutomationSelectionPattern>(
                directList,
                UiAutomationIds.SelectionPatternId,
                UiAutomationIds.SelectionPattern
            );

            if (directSelection is not null)
            {
                var displayRowIndex = rowIndex + reading.UnparsedReachableCount;
                SelectDisplayRowByKeys(reading.ListWindow, displayRowIndex);
                using var selectedDirect = SelectedRow(directSelection);

                if (
                    selectedDirect is not null && shouldCancel?.Invoke() != true
                    && ElementRequest != 0
                    && selectedDirect.Target.BuildUpdatedCache(ElementRequest, out var cachedDirectPointer) >= 0
                    && cachedDirectPointer != 0
                )
                {
                    using var cachedDirect = ComHandle<IUIAutomationElement>.Own(cachedDirectPointer);

                    if (
                        cachedDirect is not null
                            && Describe(cachedDirect.Pointer, 0) is { } directFound
                            && ParseRowText(directFound.Text) is { } directParsed
                            && DescribeRow(directParsed) is var directMeta
                            && string.Equals(directMeta.Expression, expression, StringComparison.Ordinal)
                            && LocalsNestingResolver.IsRowExpandable(
                                directFound.State == UiAutomationIds.Expanded,
                                directMeta.Value,
                                directMeta.Type
                            )
                    )
                    {
                        var directBounds = CurrentBounds(selectedDirect.Target);

                        if (
                            TryPostExpanderClick(
                                reading.ListWindow,
                                directBox,
                                directBounds,
                                depth,
                                expression,
                                rowIndex,
                                directBounds
                            )
                        )
                        {
                            ArmToggleHint(reading, rowIndex, expression, depth);
                            return;
                        }
                    }
                }
            }

            // Display index did not match (for example an unparsed row shifted display indices);
            // fall back to full tail recovery.
            RecoverTail(reading, retainElements: true, shouldCancel: shouldCancel);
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
                    ArmToggleHint(reading, rowIndex, expression, depth);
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
        var tier2DisplayRowIndex = rowIndex + reading.UnparsedReachableCount;
        SelectDisplayRowByKeys(reading.ListWindow, tier2DisplayRowIndex);

        using var selection = Pattern<IUIAutomationSelectionPattern>(
            list,
            UiAutomationIds.SelectionPatternId,
            UiAutomationIds.SelectionPattern
        );
        using var selectedNow = selection is null ? null : SelectedRow(selection);
        var row = selectedNow is not null ? CurrentBounds(selectedNow.Target) : CurrentBounds(element.Target);

        if (TryPostExpanderClick(reading.ListWindow, box, row, depth, expression, rowIndex, before))
        {
            // The rows below an expanded block are read again at once, not a second from now.
            ArmToggleHint(reading, rowIndex, expression, depth);
        }
    }

    public override void Dispose()
    {
        ClearCachedControls();
        _walker?.Dispose();
        _walker = null;
        base.Dispose();
    }
}
