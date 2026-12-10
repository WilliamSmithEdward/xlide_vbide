using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Vba;

/// <summary>
/// The two lines the attribute features have to recognise in a module's code: a procedure's
/// header and a module-level variable's declaration. One spelling of each, shared, so that what
/// binds an annotation (AttributeAnnotations), what places an attribute line (AttributeRewriter)
/// and what reports an attribute nothing annotates (AttributeDrift) cannot drift from each other.
/// </summary>
internal static class DeclarationSyntax
{
    private const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled;

    /// <summary>A Sub, Function or Property leg, with its name in <c>name</c>.</summary>
    public static readonly Regex ProcedureHeader = new(
        @"^\s*(?:(?:public|private|friend)\s+)?(?:static\s+)?(?:sub|function|property\s+(?:get|let|set))\s+(?<name>\p{L}[\p{L}\p{N}_]*)",
        Options);

    /// <summary>
    /// A module-level variable, with its name in <c>name</c>: Dim, Private, Public or Global,
    /// WithEvents or not, an array or not. Const, Type, Enum, Declare and Event open with the same
    /// keywords and are not variables - none of them carries a VB_VarDescription - so the word
    /// after the visibility is checked before it is taken for a name; without that check an
    /// annotation above <c>Private Const Limit = 9</c> bound to a variable called Const.
    /// </summary>
    public static readonly Regex VariableDeclaration = new(
        @"^\s*(?:dim|private|public|global)\s+(?:withevents\s+)?(?!(?:const|type|enum|declare|event|withevents|sub|function|property|static)\b)(?<name>\p{L}[\p{L}\p{N}_]*)\b",
        Options);

    /// <summary>
    /// The index of the last line of a statement that starts at <paramref name="at"/>: the line
    /// itself, or the last of the lines a trailing underscore continues it onto. An attribute
    /// line belongs after the whole statement, not in the middle of it.
    /// </summary>
    public static int LastLineOf(System.Collections.Generic.IReadOnlyList<string> lines, int at)
    {
        var last = at;
        while (last < lines.Count - 1 && HasLineContinuation(lines[last]))
        {
            last++;
        }
        return last;
    }

    /// <summary>
    /// True when the code portion of <paramref name="line"/> (outside string literals and
    /// trailing comments) ends with a VBA line continuation (<c> _</c>, MS-VBAL 3.2.2).
    /// </summary>
    public static bool HasLineContinuation(string line)
    {
        var inString = false;
        var codeEnd = line.Length;
        for (var i = 0; i < line.Length; i++)
        {
            var ch = line[i];
            if (inString)
            {
                if (ch == '"')
                {
                    if (i + 1 < line.Length && line[i + 1] == '"')
                    {
                        i++;
                    }
                    else
                    {
                        inString = false;
                    }
                }
                continue;
            }

            if (ch == '"')
            {
                inString = true;
            }
            else if (ch == '\'')
            {
                codeEnd = i;
                break;
            }
        }

        while (codeEnd > 0 && char.IsWhiteSpace(line[codeEnd - 1]))
        {
            codeEnd--;
        }

        return codeEnd >= 2 && line[codeEnd - 1] == '_' && char.IsWhiteSpace(line[codeEnd - 2]);
    }
}
