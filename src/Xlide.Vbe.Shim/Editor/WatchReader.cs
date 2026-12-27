using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Reads what the editor's own Watches window holds: each watch is a list item whose name is
/// the row's four columns run together. The editor exposes no debugger object - no watches, no
/// values - so its own window is the only place this information surfaces.
///
/// The window it reads is a GHOST PALETTE, prepared exactly the way the Locals one is (see
/// AddInSession.PrepareLocalsGhost and lesson 29): floated through the object model, made
/// layered at alpha zero, and parked off the virtual screen. The editor feeds any window with
/// a paintable surface, and a layered window always has one, so the ghost is fed through every
/// break and step while being impossible to see.
///
/// The connection, the guarded walk, the fault backoff and the disposal live on
/// GhostWindowReader, shared with the Locals reader; this class keeps what is particular to
/// Watches - only list items matter, and a row splits into four columns.
/// </summary>
internal sealed class WatchReader : GhostWindowReader
{
    /// <summary>One row of the Watches window, its four columns separated.</summary>
    public readonly record struct WatchRow(string Expression, string Value, string Type, string Context);

    private Xlide.Vbe.Core.Editor.DebuggerRowParser.WatchRowHeaders? _liveHeaders;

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
    public IReadOnlyList<WatchRow>? Read()
    {
        List<string>? rawRows = null;
        List<string>? headerNames = null;

        var walked = TryWalk(
            type => type is UiAutomationIds.ListItemControl or UiAutomationIds.HeaderItemControl,
            element =>
            {
                if (element.ControlType == UiAutomationIds.HeaderItemControl)
                {
                    var trimmedHeader = element.Text.Trim();

                    if (trimmedHeader.Length > 0)
                    {
                        (headerNames ??= []).Add(trimmedHeader);
                    }

                    return;
                }

                (rawRows ??= []).Add(element.Text);
            }
        );

        if (!walked)
        {
            return null;
        }

        // Resolve live headers AFTER the full walk so UIA tree order (list items preceding header
        // items) never leaves _liveHeaders null on the first read (#545).
        if (headerNames is { Count: >= 3 })
        {
            _liveHeaders = new Xlide.Vbe.Core.Editor.DebuggerRowParser.WatchRowHeaders(
                headerNames[^3],
                headerNames[^2],
                headerNames[^1]
            );
        }

        else if (_liveHeaders is null && ReadWin32HeaderColumnNames() is { Length: >= 3 } win32Headers)
        {
            _liveHeaders = new Xlide.Vbe.Core.Editor.DebuggerRowParser.WatchRowHeaders(
                win32Headers[^3],
                win32Headers[^2],
                win32Headers[^1]
            );
        }

        if (rawRows is null)
        {
            return [];
        }

        var rows = new List<WatchRow>(rawRows.Count);

        foreach (var raw in rawRows)
        {
            if (ParseRow(raw, _liveHeaders) is { } row)
            {
                rows.Add(row);
            }
        }

        return rows;
    }

    /// <summary>
    /// One row's columns, split back apart using live UIA column headers when available and
    /// falling back to known localized VBE header tables (#533).
    /// </summary>
    internal static WatchRow? ParseRow(
        string text,
        Xlide.Vbe.Core.Editor.DebuggerRowParser.WatchRowHeaders? liveHeaders = null
    ) =>
        Xlide.Vbe.Core.Editor.DebuggerRowParser.ParseWatchRow(text, liveHeaders) is { } parsed
            ? new WatchRow(parsed.Expression, parsed.Value, parsed.Type, parsed.Context)
            : null;
}
