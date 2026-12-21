using System.Text;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Names;

/// <summary>What a defined name holds, read from its definition. Decides the glyph it wears.</summary>
public enum DefinedNameKind
{
    /// <summary>Anything else: a calculation.</summary>
    Formula,

    /// <summary>A custom function: <c>=LAMBDA(...)</c>.</summary>
    Lambda,

    /// <summary>One or more cell references and nothing else.</summary>
    Range,

    /// <summary>A number, a string, a logical value, or an array constant.</summary>
    Constant,

    /// <summary>A definition holding <c>#REF!</c>: what it pointed at is gone.</summary>
    Broken,
}

/// <summary>
/// The parts of Excel's defined names (the Name Manager) that need no Excel to work out.
///
/// What Excel's object model hands over was probed in a live Excel on 2026-12-20: a sheet-scoped
/// name reads back as <c>Sheet1!LocalRange</c>, a definition as English A1 text with its line
/// breaks kept, and a workbook that uses LAMBDA or Python also holds hidden names Excel makes for
/// itself (<c>_xlfn.LAMBDA</c>, <c>_xlpm.x</c>, <c>_xlfn._xlws.PY</c>) which the Name Manager never
/// shows and nobody should edit.
/// </summary>
public static partial class WorkbookNames
{
    /// <summary>The prefixes of names Excel keeps for its own bookkeeping.</summary>
    private static readonly string[] InternalPrefixes = ["_xlfn.", "_xlpm.", "_xlws.", "_xleta.", "_xludf."];

    /// <summary>
    /// True for a name Excel made for itself: future-function placeholders and LAMBDA parameters.
    /// These are hidden in the Name Manager, read <c>=#NAME?</c>, and are rebuilt by Excel.
    /// </summary>
    public static bool IsInternal(string? fullName)
    {
        if (string.IsNullOrEmpty(fullName))
        {
            return false;
        }

        var name = SplitScope(fullName).Name;
        foreach (var prefix in InternalPrefixes)
        {
            if (name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Splits Excel's full name of a defined name into its sheet scope and its own name:
    /// <c>Sheet1!Total</c> is (<c>Sheet1</c>, <c>Total</c>), <c>'My Sheet'!Total</c> is
    /// (<c>My Sheet</c>, <c>Total</c>), and a workbook-level <c>Total</c> is (null, <c>Total</c>).
    /// </summary>
    public static (string? Scope, string Name) SplitScope(string fullName)
    {
        ArgumentNullException.ThrowIfNull(fullName);
        if (fullName.StartsWith('\''))
        {
            // A quoted sheet name: '' is a quote inside it, and the closing quote is followed by '!'.
            var sheet = new StringBuilder();
            for (var i = 1; i < fullName.Length; i++)
            {
                if (fullName[i] == '\'')
                {
                    if (i + 1 < fullName.Length && fullName[i + 1] == '\'')
                    {
                        sheet.Append('\'');
                        i++;
                        continue;
                    }

                    return i + 1 < fullName.Length && fullName[i + 1] == '!'
                        ? (sheet.ToString(), fullName[(i + 2)..])
                        : (null, fullName);
                }

                sheet.Append(fullName[i]);
            }

            return (null, fullName);
        }

        var bang = fullName.IndexOf('!');
        return bang > 0 ? (fullName[..bang], fullName[(bang + 1)..]) : (null, fullName);
    }

    /// <summary>
    /// Excel's full name for a name in a scope: the name alone at workbook level, the sheet and
    /// a <c>!</c> before it otherwise, the sheet quoted when its name needs it.
    /// </summary>
    public static string QualifiedName(string? scope, string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (string.IsNullOrEmpty(scope))
        {
            return name;
        }

        return PlainSheetName().IsMatch(scope)
            ? $"{scope}!{name}"
            : $"'{scope.Replace("'", "''", StringComparison.Ordinal)}'!{name}";
    }

    /// <summary>What a definition holds, judged from its text.</summary>
    public static DefinedNameKind Classify(string? refersTo)
    {
        var body = (refersTo ?? string.Empty).Trim();
        if (body.StartsWith('='))
        {
            body = body[1..].Trim();
        }

        if (body.Length == 0)
        {
            return DefinedNameKind.Formula;
        }

        if (LambdaStart().IsMatch(body))
        {
            return DefinedNameKind.Lambda;
        }

        if (body.Contains("#REF!", StringComparison.OrdinalIgnoreCase))
        {
            return DefinedNameKind.Broken;
        }

        if (NumberConstant().IsMatch(body)
            || StringConstant().IsMatch(body)
            || body.Equals("TRUE", StringComparison.OrdinalIgnoreCase)
            || body.Equals("FALSE", StringComparison.OrdinalIgnoreCase)
            || ArrayConstant().IsMatch(body))
        {
            return DefinedNameKind.Constant;
        }

        return ReferenceUnion().IsMatch(body) ? DefinedNameKind.Range : DefinedNameKind.Formula;
    }

    /// <summary>
    /// Turns what was typed into a tab into a definition Excel takes, or null when there is
    /// nothing to write. Line breaks become Excel's own (LF), trailing blank lines go, and a
    /// definition that does not start with <c>=</c> gets one: without it Excel would store the
    /// whole text as a string constant, which is never what an edited formula meant.
    /// </summary>
    public static string? ForWrite(string? text)
    {
        if (text is null)
        {
            return null;
        }

        var normal = text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n').TrimEnd();
        var start = normal.TrimStart();
        if (start.Length == 0)
        {
            return null;
        }

        return start.StartsWith('=') ? start : "=" + start;
    }

    [GeneratedRegex(@"^LAMBDA\s*\(", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex LambdaStart();

    [GeneratedRegex(@"^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?%?$", RegexOptions.CultureInvariant)]
    private static partial Regex NumberConstant();

    [GeneratedRegex(@"^""([^""]|"""")*""$", RegexOptions.CultureInvariant)]
    private static partial Regex StringConstant();

    // An array constant holds constants only: anything that looks like a call or a reference
    // (a letter run followed by a digit or a parenthesis) makes it a formula instead.
    [GeneratedRegex(@"^\{(""([^""]|"""")*""|[^""(){}!:]|)*\}$", RegexOptions.CultureInvariant)]
    private static partial Regex ArrayConstant();

    [GeneratedRegex(@"^[A-Za-z_][A-Za-z0-9_.]*$", RegexOptions.CultureInvariant)]
    private static partial Regex PlainSheetName();

    /// <summary>
    /// One reference, or several joined by commas: optional sheet (quoted or plain, with an
    /// optional [book]), then a cell, a cell range, whole columns or whole rows.
    /// </summary>
    [GeneratedRegex(
        @"^(?:(?:'(?:[^']|'')+'|\[[^\]]+\][^!,]*|[A-Za-z0-9_.]+)!)?(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)"
        + @"(?:\s*,\s*(?:(?:'(?:[^']|'')+'|\[[^\]]+\][^!,]*|[A-Za-z0-9_.]+)!)?(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+))*$",
        RegexOptions.CultureInvariant)]
    private static partial Regex ReferenceUnion();
}
