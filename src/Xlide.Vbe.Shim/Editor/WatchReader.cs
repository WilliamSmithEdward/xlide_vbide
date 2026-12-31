using Xlide.Vbe.Core.Editor;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Reads what the editor's own Watches window holds: each watch is a list item whose name is
/// the row's four columns run together, with full tree nesting, tail recovery, and expand/collapse
/// toggling inherited from <see cref="GhostTreeReader{TRow}"/> (#608).
/// </summary>
internal sealed class WatchReader : GhostTreeReader<WatchReader.WatchRow>
{
    /// <summary>One row of the Watches window, its four columns separated plus tree state.</summary>
    public readonly record struct WatchRow(
        string Expression,
        string Value,
        string Type,
        string Context,
        int Depth = 0,
        bool Expandable = false,
        bool Expanded = false,
        int? NativeIndex = null
    );

    private DebuggerRowParser.WatchRowHeaders? _liveHeaders;

    private WatchReader(nint window) : base(window, "watch") { }

    /// <summary>
    /// Prepares a reader for the window, or null when the accessibility interface cannot reach
    /// it. A host without it loses the panel; the police pass hides the native window.
    /// </summary>
    public static WatchReader? Create(nint window)
    {
        if (window == 0)
        {
            return null;
        }

        var reader = new WatchReader(window);

        if (!reader.Connect())
        {
            reader.Dispose();
            return null;
        }

        return reader;
    }

    /// <summary>The window's current rows, or null when it cannot be read.</summary>
    public IReadOnlyList<WatchRow>? Read(long tailEpoch = 0, Func<bool>? shouldCancel = null) =>
        ReadTree(tailEpoch, shouldCancel)?.Rows;

    protected override bool HasResolvedHeaders => _liveHeaders is not null;

    protected override void UpdateHeaders(IReadOnlyList<string>? headerNames)
    {
        if (headerNames is { Count: >= 3 })
        {
            _liveHeaders = new DebuggerRowParser.WatchRowHeaders(headerNames[^3], headerNames[^2], headerNames[^1]);
        }

        else if (_liveHeaders is null && ReadWin32HeaderColumnNames() is { Length: >= 3 } win32Headers)
        {
            _liveHeaders = new DebuggerRowParser.WatchRowHeaders(win32Headers[^3], win32Headers[^2], win32Headers[^1]);
        }
    }

    protected override WatchRow? ParseRowText(string text) => ParseRow(text, _liveHeaders);

    protected override bool MatchesRowTarget(WatchRow row, string expression, string? context) =>
        string.Equals(row.Expression, expression, StringComparison.Ordinal)
            && (context is null || string.Equals(row.Context, context, StringComparison.Ordinal));

    protected override RowMeta DescribeRow(WatchRow row) => new(row.Expression, row.Value, row.Type, row.Depth);

    protected override WatchRow WithDepth(WatchRow row, int depth) => row with { Depth = depth };

    protected override WatchRow WithExpandState(WatchRow row, bool expandable, bool expanded) =>
        row with
        {
            Expandable = expandable,
            Expanded = expanded
        };

    protected override WatchRow WithNativeIndex(WatchRow row, int? nativeIndex) =>
        row with { NativeIndex = nativeIndex };

    protected override WatchRow CreateTruncationPlaceholder(int depth) =>
        new(TruncatedRowExpression, TruncatedRowValue, string.Empty, string.Empty, Depth: depth, NativeIndex: -1);

    // VBE7's Watches list reserves a 16px watch-type icon column (eyeglasses / break glyph) to
    // the left of the tree expander at 96 DPI, shifting every level's expander box right by 16px
    // relative to the Locals list (#608).
    protected override int ExpanderOffsetPx(int depth) => 22 + Math.Clamp(depth, 0, 10) * 14;

    /// <summary>
    /// One row's columns, split back apart using live UIA column headers when available and
    /// falling back to known localized VBE header tables (#533).
    /// </summary>
    internal static WatchRow? ParseRow(string text, DebuggerRowParser.WatchRowHeaders? liveHeaders = null) =>
        DebuggerRowParser.ParseWatchRow(text, liveHeaders) is { } parsed
            ? new WatchRow(parsed.Expression, parsed.Value, parsed.Type, parsed.Context)
            : null;
}
