using System.Text.Json;
using System.Text.Json.Serialization;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// What the native editor was showing before this add-in put it away, so a session that stops
/// can put it back (#191).
///
/// The add-in hides the editor's own Project Explorer, Properties and Immediate windows and
/// every toolbar, and the editor then saves that hidden arrangement as its own when Office
/// closes. A developer who turned the add-in off, or removed it, opened an editor with nothing
/// in it and had to bring each window and toolbar back by hand.
///
/// <see cref="Windows"/> are the editor's window types that were visible (vbext_WindowType: 3
/// Watch, 4 Locals, 5 Immediate, 6 Project Explorer, 7 Properties, 10 the form designer's
/// Toolbox). <see cref="Docked"/> are
/// the ones of those that were docked in the main window, which matters only for the two the
/// add-in floats. <see cref="Toolbars"/> are command bar names, the unlocalised ones.
/// <see cref="Restored"/> says the last session to stop put all of it back, which is what makes
/// the next session's own reading of the editor the truth again.
/// </summary>
public sealed record NativeLayout(int[] Windows, int[] Docked, string[] Toolbars, bool Restored)
{
    /// <summary>The Project Explorer, in the editor's window types.</summary>
    public const int ProjectExplorer = 6;

    /// <summary>The Properties window, in the editor's window types.</summary>
    public const int Properties = 7;

    /// <summary>
    /// The form designer's Toolbox. The editor shows it only while a designer has the focus,
    /// so "visible" here is its standing permission to appear, which is what the add-in takes
    /// away when it puts it down.
    /// </summary>
    public const int Toolbox = 10;

    /// <summary>The one toolbar the editor shows until somebody changes that.</summary>
    public const string StandardToolbar = "Standard";

    /// <summary>
    /// The editor as it ships: the Project Explorer and Properties docked, the Toolbox there
    /// for a designer, and the Standard toolbar. What is assumed of an editor whose own arrangement an earlier version of this
    /// add-in hid without recording.
    /// </summary>
    public static NativeLayout Factory { get; } = new(
        [ProjectExplorer, Properties, Toolbox],
        [ProjectExplorer, Properties],
        [StandardToolbar],
        Restored: false
    );

    /// <summary>
    /// What a starting session must remember, given what was remembered and what the editor is
    /// showing now.
    ///
    /// A record that was restored is finished business: the editor has since been the
    /// developer's to arrange, so what it shows now is the truth, including a window they
    /// closed on purpose. A record that was NOT restored is a session that died with the
    /// editor's windows hidden; what it shows now may be this add-in's own doing, so the record
    /// is kept and anything newly visible joins it. No record at all is a first run, or a
    /// version from before there was one: with an earlier version's files on the machine and
    /// nothing showing, the editor's shipped arrangement is the best account of what was taken.
    /// </summary>
    public static NativeLayout Begin(NativeLayout? remembered, NativeLayout observed, bool earlierVersionRan)
    {
        ArgumentNullException.ThrowIfNull(observed);

        if (remembered is null)
        {
            var nothingShowing = observed.Windows.Length == 0 && observed.Toolbars.Length == 0;
            return (earlierVersionRan && nothingShowing ? Factory : observed) with { Restored = false };
        }

        if (remembered.Restored)
        {
            return observed with { Restored = false };
        }

        return new NativeLayout(
            [
                .. remembered.Windows
                    .Union(observed.Windows)
                    .Order()
            ],
            [
                .. remembered.Docked
                    .Union(observed.Docked)
                    .Order()
            ],
            [.. remembered.Toolbars.Union(observed.Toolbars, StringComparer.OrdinalIgnoreCase)],
            Restored: false
        );
    }

    /// <summary>This record with one more window to put back, or itself when it already has it.</summary>
    public NativeLayout WithWindow(int type) =>
        Windows.Contains(type)
            ? this
            : this with
            {
                Windows =
                [
                    .. Windows
                        .Append(type)
                        .Order()
                ]
            };

    public string ToJson() => JsonSerializer.Serialize(this, NativeLayoutContext.Default.NativeLayout);

    /// <summary>
    /// Reads a record. Anything unreadable answers null, which is "no record": a damaged file
    /// must cost a toolbar at worst, never a session.
    /// </summary>
    public static NativeLayout? Parse(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
        {
            return null;
        }

        try
        {
            var read = JsonSerializer.Deserialize(json, NativeLayoutContext.Default.NativeLayout);
            return read is null
                ? null
                : new NativeLayout(read.Windows ?? [], read.Docked ?? [], read.Toolbars ?? [], read.Restored);
        }

        catch (JsonException)
        {
            return null;
        }
    }
}

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase)]
[JsonSerializable(typeof(NativeLayout))]
public sealed partial class NativeLayoutContext : JsonSerializerContext;
