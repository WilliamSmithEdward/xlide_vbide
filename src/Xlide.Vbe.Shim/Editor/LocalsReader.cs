using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Reads what the editor's own Locals window holds: each variable is a list item whose name is
/// the row's columns run together, and an edit control names the broken procedure. The editor
/// exposes no debugger object - no stack, no frames, no variables - so its own window is the
/// only place this information surfaces.
///
/// The window it reads is the GHOST PALETTE (see AddInSession.PrepareLocalsGhost): the native
/// Locals window floated through the object model, made layered at alpha zero, and parked off
/// the virtual screen. Tree walking, tail recovery, and expand/collapse toggling live on
/// <see cref="GhostTreeReader{TRow}"/>, shared with <see cref="WatchReader"/>.
/// </summary>
internal sealed class LocalsReader : GhostTreeReader<LocalsReader.LocalRow>
{
    /// <summary>One row of the Locals window, its three columns separated.</summary>
    public readonly record struct LocalRow(
        string Expression,
        string Value,
        string Type,
        int Depth = 0,
        bool Expandable = false,
        bool Expanded = false,
        int? NativeIndex = null
    );

    /// <summary>A reading: which procedure is broken, and the variables in scope.</summary>
    public sealed record LocalsSnapshot(string? Context, IReadOnlyList<LocalRow> Rows);

    private DebuggerRowParser.LocalRowHeaders? _liveHeaders;

    private LocalsReader(nint window) : base(window, "locals") { }

    /// <summary>
    /// Prepares a reader for the window, or null when the accessibility interface cannot reach
    /// it. A host without it loses the panel; the police pass hides the native window.
    /// </summary>
    public static LocalsReader? Create(nint window)
    {
        if (window == 0)
        {
            return null;
        }

        var reader = new LocalsReader(window);

        if (!reader.Connect())
        {
            reader.Dispose();
            return null;
        }

        return reader;
    }

    /// <summary>
    /// The window's current content, or null when it cannot be read.
    ///
    /// The placeholder rows the window shows outside a break - "&lt;No Variables&gt;" - do not
    /// parse as rows, so an idle window reads as an empty snapshot rather than as a variable
    /// with an angle-bracketed name.
    /// </summary>
    public LocalsSnapshot? Read(long tailEpoch = 0, Func<bool>? shouldCancel = null) =>
        ReadTree(tailEpoch, shouldCancel) is { } result ? new LocalsSnapshot(result.Context, result.Rows) : null;

    internal static bool IsArrayChildExpression(string parentExpression, string childExpression) =>
        LocalsNestingResolver.IsArrayChildExpression(parentExpression, childExpression);

    protected override bool HasResolvedHeaders => _liveHeaders is not null;
    protected override bool NeedsExtraContext => true;

    protected override bool WantExtraControlType(int controlType) =>
        controlType is UiAutomationIds.EditControl or UiAutomationIds.PaneControl;

    protected override bool OnExtraElement(RowsReading reading, WalkedElement element)
    {
        var text = element.Text;

        if (element.ControlType == UiAutomationIds.EditControl && text.Length > 0)
        {
            reading.Context = text;
            return true;
        }

        if (reading.Context is null && IsContextText(text))
        {
            // The context box reaches the accessibility tree as a bare pane, not an edit
            // (measured 2026-08-05: pane named "VBAProject.BreakProbe.BreakHere" beside panes
            // named "" and "..."), so a pane may carry the context but never outranks a real
            // edit. An empty edit does not count as a context.
            reading.Context = text;
            return true;
        }

        return false;
    }

    protected override void UpdateHeaders(IReadOnlyList<string>? headerNames)
    {
        if (headerNames is { Count: >= 3 })
        {
            _liveHeaders = new DebuggerRowParser.LocalRowHeaders(headerNames[^3], headerNames[^2], headerNames[^1]);
        }

        else if (_liveHeaders is null && ReadWin32HeaderColumnNames() is { Length: >= 3 } win32Headers)
        {
            _liveHeaders = new DebuggerRowParser.LocalRowHeaders(win32Headers[^3], win32Headers[^2], win32Headers[^1]);
        }
    }

    protected override LocalRow? ParseRowText(string text) => ParseRow(text, _liveHeaders);

    protected override RowMeta DescribeRow(LocalRow row) => new(row.Expression, row.Value, row.Type, row.Depth);

    protected override LocalRow WithDepth(LocalRow row, int depth) => row with { Depth = depth };

    protected override LocalRow WithExpandState(LocalRow row, bool expandable, bool expanded) =>
        row with
        {
            Expandable = expandable,
            Expanded = expanded
        };

    protected override LocalRow WithNativeIndex(LocalRow row, int? nativeIndex) =>
        row with { NativeIndex = nativeIndex };

    protected override LocalRow CreateTruncationPlaceholder(int depth) =>
        new(TruncatedRowExpression, TruncatedRowValue, string.Empty, Depth: depth, NativeIndex: -1);

    /// <summary>
    /// Whether a pane's text reads as the broken procedure's path. The real one is dotted
    /// ("VBAProject.Module1.Test"); its neighbours are empty or the call-stack button's "...".
    /// </summary>
    internal static bool IsContextText(string text) =>
        text.Contains('.', StringComparison.Ordinal) && text.Any(char.IsLetter);

    /// <summary>
    /// One row's columns, split back apart using live UIA column headers when available and
    /// falling back to known localized VBE header tables (#533).
    /// </summary>
    internal static LocalRow? ParseRow(string text, DebuggerRowParser.LocalRowHeaders? liveHeaders = null) =>
        DebuggerRowParser.ParseLocalRow(text, liveHeaders) is { } parsed
            ? new LocalRow(parsed.Expression, parsed.Value, parsed.Type)
            : null;
}
