using System.Text.RegularExpressions;
using Xlide.Vbe.Core.Vba;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// An event handler in a module's text, found or written the way the native code window's
/// Object and Procedure lists write one (#101).
///
/// The placement is the VBE's, measured 2026-10-12 against its own CodeModule.CreateEventProc on
/// a disposable workbook, whole module text compared: a new handler goes before the first event
/// handler in the module - of any of its objects, ordinary procedures not counted - whose name
/// sorts after its own, at the first line of that handler's leading comments, so the handlers
/// stay in name order however they were written; with none after it, at the end of the module.
/// The declaration is the VBE's too: <c>Private Sub Object_Event(params)</c>, one blank line,
/// <c>End Sub</c>.
/// </summary>
public static partial class EventHandlers
{
    /// <summary>The line (0-based) of a handler's declaration in any spelling, or -1 when absent.</summary>
    public static int Find(string source, string objectName, string eventName)
    {
        var target = $"{objectName}_{eventName}";
        var lines = Lines(source);

        for (var i = 0; i < lines.Length; i++)
        {
            if (
                SubDeclaration().Match(lines[i]) is { Success: true } match
                && string.Equals(match.Groups["name"].Value, target, StringComparison.OrdinalIgnoreCase)
            )
            {
                return i;
            }
        }

        return -1;
    }

    /// <summary>
    /// The module's text with a new handler placed where the native editor places it, and the
    /// 1-based line of its declaration. <paramref name="handlers"/> names every handler the
    /// module's objects can have (<c>Object_Event</c>), which tells a handler from an ordinary
    /// procedure. The caller has checked that the handler is not there.
    /// </summary>
    public static (string Text, int Header) Place(
        string source,
        string objectName,
        string eventName,
        string parameters,
        IReadOnlySet<string> handlers
    )
    {
        var name = $"{objectName}_{eventName}";
        var stub = new[]
        {
            $"Private Sub {name}({parameters})",
            string.Empty,
            "End Sub"
        };
        var eol = source.Contains("\r\n", StringComparison.Ordinal) || !source.Contains('\n') ? "\r\n" : "\n";
        var lines = Lines(source);
        var next = Array.FindIndex(
            lines,
            line => SubDeclaration().Match(line) is { Success: true } match
                && match.Groups["name"].Value is var existing
                && handlers.Contains(existing)
                && string.Compare(existing, name, StringComparison.InvariantCultureIgnoreCase) > 0
        );

        if (next < 0)
        {
            var trimmedCount = lines.Length;

            while (trimmedCount > 0 && lines[trimmedCount - 1].Length == 0)
            {
                trimmedCount--;
            }

            if (trimmedCount == 0)
            {
                return (string.Join(eol, stub) + eol, 1);
            }

            var prefix = string.Join(eol, lines.Take(trimmedCount));
            return ($"{prefix}{eol}{eol}{string.Join(eol, stub)}{eol}", trimmedCount + 2);
        }

        // Up over the handler's leading comments and the blank lines among them, stopping before
        // module-level annotations (such as '@Folder or '@ModuleDescription) which must remain in
        // the declarations section above the first procedure.
        var at = next;

        while (
            at > 0
            && (lines[at - 1].Trim().Length == 0
                || (DeclarationSyntax.IsCommentLine(lines[at - 1]) && !IsModuleAnnotation(lines[at - 1])))
        )
        {
            at--;
        }

        while (at < next && lines[at].Trim().Length == 0)
        {
            at++;
        }

        var placed = lines
            .Take(at)
            .Concat(stub)
            .Append(string.Empty)
            .Concat(lines.Skip(at));
        return (string.Join(eol, placed), at + 1);
    }

    [GeneratedRegex(
        @"^\s*'\s*@(?:Folder|PredeclaredId|Exposed|ModuleDescription|TestModule|IgnoreModule)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex ModuleAnnotation();

    [GeneratedRegex(
        @"^\s*(?:(?:Public|Private|Friend)\s+(?:Static\s+)?|Static\s+(?:(?:Public|Private|Friend)\s+)?)?Sub\s+(?<name>\w+)\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex SubDeclaration();

    private static bool IsModuleAnnotation(string line) => ModuleAnnotation().IsMatch(line);

    private static string[] Lines(string source) =>
        source
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n')
            .Split('\n');
}
