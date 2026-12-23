using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Vba;

/// <summary>
/// The folder a module says it belongs to, read off a comment at the top of its code.
///
/// The convention is Rubberduck's: a comment of the form <c>'@Folder("Parent.Child")</c> in the
/// declarations section, with a dot between a parent and its child. A project that already
/// carries these keeps its organisation here without editing a line, and one written here reads
/// the same way there. The folders are not a thing the workbook stores: they are a way of
/// DRAWING the annotations that are already in the modules, which is also how the original
/// describes its own ("folders don't really exist: they are merely a UI rendering of annotation
/// comments in existing modules").
///
/// What is accepted is wider than what is written. The documented form is the one above; the
/// same annotation is also read without its parentheses, without its quotes, and in any letter
/// case, because the comment is typed by hand and a folder that vanishes over a missing bracket
/// would read as a tree that lost a module. <see cref="Canonical"/> is the one spelling this
/// product ever writes.
///
/// Only the declarations section is read. An annotation below the first procedure is a comment
/// like any other, which is where the convention puts it too; and the first one found is the one
/// that counts, so a module carrying two does not flicker between them.
/// </summary>
public static partial class FolderAnnotation
{
    private const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;

    // 'Folder("A.B")   'Folder "A.B"   'Folder(A.B)   'Folder A.B   - and @folder in any case.
    // The name has to END there: whitespace, a bracket, a quote or the line's end may follow it,
    // so "@Folder-ish" and "@Folders" are prose. The parenthesised, quoted form is tried first
    // so a path holding a space survives; the bare form ends at whitespace because the rest of
    // such a line is prose.
    [GeneratedRegex(
        @"^\s*'\s*@folder(?=\s|\(|""|$)\s*(?:\(\s*""(?<quoted>[^""]*)""\s*\)|""(?<bare>[^""]*)""|\(\s*(?<unquoted>[^)""]*?)\s*\)|(?<word>\S+))?",
        Options
    )]
    private static partial Regex Annotation();

    /// <summary>
    /// The folder path the module's declarations section names, normalized: every segment
    /// trimmed, empty segments dropped, joined by dots. Null when there is no annotation, or the
    /// annotation names nothing.
    /// </summary>
    public static string? Of(string? source)
    {
        if (string.IsNullOrEmpty(source) || !source.Contains('@'))
        {
            return null;
        }

        var start = 0;

        while (start < source.Length)
        {
            var (lineEnd, nextStart, hasBreak) = NextLineBreak(source, start);
            var lineSpan = source.AsSpan(start, lineEnd - start);
            var trimmed = lineSpan.TrimStart();

            if (!trimmed.IsEmpty)
            {
                if (trimmed.StartsWith('\''))
                {
                    if (trimmed.Contains('@'))
                    {
                        var match = Annotation().Match(lineSpan.ToString());

                        if (match.Success)
                        {
                            var raw = match.Groups["quoted"].Success
                                ? match.Groups["quoted"].Value
                                : match.Groups["bare"].Success
                                    ? match.Groups["bare"].Value
                                    : match.Groups["unquoted"].Success
                                        ? match.Groups["unquoted"].Value
                                        : match.Groups["word"].Success ? match.Groups["word"].Value : string.Empty;

                            return Normalize(raw);
                        }
                    }
                }

                else if (DeclarationSyntax.IsProcedureHeader(trimmed))
                {
                    return null;
                }
            }

            if (!hasBreak)
            {
                break;
            }

            start = nextStart;
        }

        return null;
    }

    /// <summary>A path with its segments trimmed and the empty ones dropped, or null when nothing is left.</summary>
    public static string? Normalize(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return null;
        }

        var kept = new List<string>();

        foreach (var segment in path.Split('.'))
        {
            var trimmed = segment.Trim();

            if (trimmed.Length > 0)
            {
                kept.Add(trimmed);
            }
        }

        return kept.Count == 0 ? null : string.Join('.', kept);
    }

    /// <summary>The one spelling this product writes: the documented, parenthesised, quoted form.</summary>
    public static string Canonical(string path) => $"'@Folder(\"{path}\")";

    /// <summary>
    /// Updates, inserts, or removes the module's Rubberduck `'@Folder` annotation in the
    /// declarations section, preserving existing line endings and leaving VBA header blocks
    /// (VERSION, BEGIN/END, Attribute VB_*) intact.
    /// </summary>
    public static string Set(string source, string? folder)
    {
        source ??= string.Empty;
        var normalized = Normalize(folder);
        var eol = source.Contains("\r\n", StringComparison.Ordinal)
            ? "\r\n"
            : source.Contains('\r') && !source.Contains('\n') ? "\r" : "\n";

        var scanner = new Sync.ModuleSync.HeaderPreambleScanner();
        var stillInHeader = true;
        var insertOffset = 0;
        List<(int Start, int LineEnd, int NextStart)>? matches = null;

        var start = 0;

        while (start < source.Length)
        {
            var (lineEnd, nextStart, hasBreak) = NextLineBreak(source, start);
            var lineSpan = source.AsSpan(start, lineEnd - start);

            if (stillInHeader && scanner.IsHeaderLine(lineSpan))
            {
                insertOffset = nextStart;

                if (!hasBreak)
                {
                    break;
                }

                start = nextStart;
                continue;
            }

            stillInHeader = false;
            var trimmed = lineSpan.TrimStart();

            if (!trimmed.IsEmpty)
            {
                if (trimmed.StartsWith('\''))
                {
                    if (trimmed.Contains('@') && Annotation().IsMatch(trimmed))
                    {
                        (matches ??= []).Add((start, lineEnd, nextStart));
                    }
                }

                else if (DeclarationSyntax.IsProcedureHeader(trimmed))
                {
                    break;
                }
            }

            if (!hasBreak)
            {
                break;
            }

            start = nextStart;
        }

        if (matches is { Count: > 0 })
        {
            var sb = new StringBuilder(source.Length + 32);
            var cursor = 0;

            for (var i = 0; i < matches.Count; i++)
            {
                var (matchStart, matchLineEnd, matchNextStart) = matches[i];
                sb.Append(source, cursor, matchStart - cursor);

                if (i == 0 && normalized is not null)
                {
                    var firstLine = source.AsSpan(matchStart, matchLineEnd - matchStart);
                    var quoteIndex = firstLine.IndexOf('\'');

                    if (quoteIndex > 0)
                    {
                        sb.Append(firstLine[..quoteIndex]);
                    }

                    sb.Append(Canonical(normalized));
                    cursor = matchLineEnd;
                }

                else
                {
                    cursor = matchNextStart;
                }
            }

            sb.Append(source, cursor, source.Length - cursor);
            return sb.ToString();
        }

        if (normalized is null)
        {
            return source;
        }

        var annotationLine = Canonical(normalized);

        if (source.Length == 0)
        {
            return annotationLine + eol;
        }

        if (insertOffset >= source.Length)
        {
            var endsWithBreak = source.EndsWith('\n') || source.EndsWith('\r');
            return string.Concat(source, endsWithBreak ? string.Empty : eol, annotationLine, eol);
        }

        return string.Concat(source.AsSpan(0, insertOffset), annotationLine, eol, source.AsSpan(insertOffset));
    }

    private static (int LineEnd, int NextStart, bool HasBreak) NextLineBreak(string source, int start)
    {
        for (var i = start; i < source.Length; i++)
        {
            var c = source[i];

            if (c == '\r')
            {
                var next = i + 1 < source.Length && source[i + 1] == '\n' ? i + 2 : i + 1;
                return (i, next, true);
            }

            if (c == '\n')
            {
                return (i, i + 1, true);
            }
        }

        return (source.Length, source.Length, false);
    }
}
