using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Vba;

/// <summary>
/// Shared VBA declaration, comment, and line-continuation syntax helpers used across attribute
/// annotations/rewriting/drift, folder annotations, breakpoints, code tags, event handlers, and
/// test support front-matter.
/// </summary>
internal static partial class DeclarationSyntax
{
    private const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;

    /// <summary>A Sub, Function or Property leg, with its name in <c>name</c>.</summary>
    public static Regex ProcedureHeader => ProcedureHeaderPattern();

    /// <summary>An API Declare Sub/Function in the declarations section, with its name in <c>name</c>.</summary>
    public static Regex DeclareHeader => DeclareHeaderPattern();

    /// <summary>
    /// A module-level variable or constant, with its name in <c>name</c>: Const (with or without
    /// Private/Public/Global), or Dim, Private, Public or Global, WithEvents or not, an array or
    /// not. Type, Enum, Declare and Event open with the same keywords and do not carry a
    /// VB_VarDescription, so they are excluded before taking a name.
    /// </summary>
    public static Regex VariableDeclaration => VariableDeclarationPattern();

    [GeneratedRegex(
        @"^\s*(?:(?:public|private|friend|global)\s+(?:static\s+)?|static\s+(?:(?:public|private|friend|global)\s+)?)?(?:sub|function|property\s+(?:get|let|set))\s+(?<name>[\p{L}_][\p{L}\p{M}\p{N}_]*)(?![\p{L}\p{M}\p{N}_])",
        Options
    )]
    private static partial Regex ProcedureHeaderPattern();

    [GeneratedRegex(
        @"^\s*(?:(?:public|private|friend|global)\s+(?:static\s+)?|static\s+(?:(?:public|private|friend|global)\s+)?)?(?:sub|function|property)\b",
        Options
    )]
    private static partial Regex AnyProcedureHeaderPattern();

    [GeneratedRegex(
        @"^\s*(?:(?:public|private|global)\s+)?declare\s+(?:ptrsafe\s+)?(?:sub|function)\s+(?<name>[\p{L}_][\p{L}\p{M}\p{N}_]*)(?![\p{L}\p{M}\p{N}_])",
        Options
    )]
    private static partial Regex DeclareHeaderPattern();

    [GeneratedRegex(
        @"^\s*(?:(?:(?:private|public|global)\s+)?const\s+|(?:dim|private|public|global)\s+(?:withevents\s+)?(?!(?:const|type|enum|declare|event|withevents|sub|function|property|static)\b))(?<name>[\p{L}_][\p{L}\p{M}\p{N}_]*)(?![\p{L}\p{M}\p{N}_])",
        Options
    )]
    private static partial Regex VariableDeclarationPattern();

    /// <summary>True when <paramref name="line"/> opens a <c>Sub</c>, <c>Function</c>, or <c>Property</c> procedure.</summary>
    public static bool IsProcedureHeader(ReadOnlySpan<char> line)
    {
        var trimmed = line.TrimStart();

        if (trimmed.IsEmpty || char.ToUpperInvariant(trimmed[0]) is not ('P' or 'F' or 'S' or 'G'))
        {
            return false;
        }

        return AnyProcedureHeaderPattern().IsMatch(trimmed);
    }

    /// <summary>True when <paramref name="line"/> begins with a VBA apostrophe or <c>Rem</c> comment.</summary>
    public static bool IsCommentLine(ReadOnlySpan<char> line)
    {
        var trimmed = line.TrimStart();

        if (trimmed.IsEmpty)
        {
            return false;
        }

        if (trimmed[0] == '\'')
        {
            return true;
        }

        return trimmed.StartsWith("Rem", StringComparison.OrdinalIgnoreCase)
            && (trimmed.Length == 3 || char.IsWhiteSpace(trimmed[3]));
    }

    /// <summary>
    /// The index of the last line of a statement that starts at <paramref name="at"/>: the line
    /// itself, or the last of the lines a trailing underscore continues it onto. An attribute
    /// line belongs after the whole statement, not in the middle of it.
    /// </summary>
    public static int LastLineOf(IReadOnlyList<string> lines, int at)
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
    public static bool HasLineContinuation(ReadOnlySpan<char> line)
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

        return EndsWithLineContinuation(line[..codeEnd]);
    }

    /// <summary>True when <paramref name="text"/> physically ends with whitespace followed by <c>_</c>.</summary>
    public static bool EndsWithLineContinuation(ReadOnlySpan<char> text)
    {
        var end = text.Length;

        while (end > 0 && char.IsWhiteSpace(text[end - 1]))
        {
            end--;
        }

        return end >= 2 && text[end - 1] == '_' && char.IsWhiteSpace(text[end - 2]);
    }
}
