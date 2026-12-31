using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Extracts and validates VBA expressions under the mouse cursor for Break-Mode data-tip
/// evaluation. Only simple identifiers and dot-separated member chains (such as <c>a</c>,
/// <c>Me.Caption</c>, or <c>ws.Name</c>) are eligible; function calls, keywords, comments,
/// string literals, and callable declarations are rejected so hovering never triggers side effects.
/// </summary>
public static partial class HoverExpression
{
    public readonly record struct Candidate(string Expression, int Start, int End);

    private const int MaxExpressionLength = 120;
    private const int MaxSegments = 6;
    private const int MaxFormattedValueLength = 200;
    private static readonly HashSet<string> BlockedIdentifiers = new(StringComparer.OrdinalIgnoreCase)
    {
        "And", "AppActivate", "As", "Attribute", "Base", "Beep", "Begin", "Boolean", "ByRef", "Byte", "ByVal", "Call",
        "Case", "ChDir", "ChDrive", "Class", "Close", "Compare", "Const", "Currency", "Date", "Debug", "Declare",
        "DeleteSetting", "Dim", "Do", "DoEvents", "Double", "Each", "Else", "ElseIf", "Empty", "End", "Enum", "Eqv",
        "Erase", "Error", "Event", "Exit", "Explicit", "False", "FileCopy", "For", "Friend", "Function", "Get",
        "Global", "GoSub", "GoTo", "If", "Imp", "Implements", "In", "Input", "InputBox", "Integer", "Is", "Kill", "Let",
        "Lib", "Like", "Line", "Lock", "Long", "LongLong", "LongPtr", "Loop", "MkDir", "Mod", "MsgBox", "Name", "New",
        "Next", "Not", "Nothing", "Null", "Object", "On", "Open", "Option", "Optional", "Or", "ParamArray", "Preserve",
        "Print", "Private", "Property", "PtrSafe", "Public", "Put", "RaiseEvent", "ReDim", "Rem", "Reset", "Resume",
        "Return", "RmDir", "SaveSetting", "Seek", "Select", "SendKeys", "Set", "SetAttr", "Shell", "Single", "Static",
        "Step", "Stop", "String", "Sub", "Then", "To", "True", "Type", "Unlock", "Until", "Variant", "VERSION", "Wend",
        "While", "Width", "With", "WithEvents", "Write", "Xor", "Alias"
    };
    private static readonly HashSet<string> BlockedMemberNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "Abort", "Activate", "Add", "AddNew", "Append", "AutoFilter", "Beep", "BeginTrans", "Calculate",
        "CalculateFull", "CalculateFullRebuild", "Cancel", "CancelBatch", "CancelUpdate", "Clear", "ClearAll",
        "ClearComments", "ClearContents", "ClearFormats", "ClearHyperlinks", "ClearNotes", "ClearOutline", "Click",
        "Clone", "Close", "CommitTrans", "Copy", "CopyFile", "CopyFolder", "CopyTo", "CreateFolder", "CreateTextFile",
        "Cut", "Delete", "DeleteFile", "DeleteFolder", "Display", "Dispose", "DoMenuItem", "Execute", "Export",
        "ExportAsFixedFormat", "Flush", "Focus", "Group", "Hide", "Import", "Insert", "Kill", "Load", "LoadFromFile",
        "Merge", "MkDir", "Move", "MoveFile", "MoveFirst", "MoveFolder", "MoveLast", "MoveNext", "MovePrevious",
        "Navigate", "Navigate2", "NextRecordset", "Open", "OpenAsTextStream", "OpenTextFile", "Paste", "PasteSpecial",
        "Pause", "Pop", "PrintOut", "PrintPreview", "Protect", "Push", "Quit", "Raise", "Read", "ReadAll", "ReadLine",
        "ReadText", "Redo", "Refresh", "RefreshAll", "Release", "Remove", "RemoveAll", "Repaint", "Requery", "Reset",
        "Resume", "Resync", "RmDir", "RollbackTrans", "Run", "Save", "SaveAs", "SaveCopyAs", "SaveToFile", "Seek",
        "Select", "Send", "SendKeys", "SendMail", "SetEOS", "SetFocus", "Shell", "Show", "Skip", "SkipLine", "Sleep",
        "Sort", "Start", "Stop", "Submit", "Terminate", "Undo", "Ungroup", "Unload", "UnMerge", "Unprotect", "Update",
        "UpdateBatch", "Wait", "Write", "WriteBlankLines", "WriteLine", "WriteText"
    };
    private static readonly string[] ErrorFragments = [
        "Compile error", "Run-time error", "Automation error", "Object variable or With block variable not set",
        "Subscript out of range", "Invalid use of", "Type mismatch", "Method or data member not found",
        "Variable not defined", "Argument not optional", "Wrong number of arguments", "Object doesn't support",
        "Out of stack space", "Overflow", "Division by zero", "Application-defined or object-defined error",
        "Can't execute code in break mode", "Not in break mode", "The native Immediate window is unavailable",
        "<unavailable>"
    ];

    /// <summary>
    /// Extracts the hovered identifier, dotted member chain, or (when
    /// <paramref name="allowLiteralSubscripts"/> is <see langword="true"/>) integer-literal-indexed
    /// array expression at <paramref name="offset"/> in <paramref name="source"/>, or returns
    /// <see langword="null"/> if the offset is not on a safe evaluable expression.
    /// </summary>
    public static Candidate? ExtractCandidate(string source, int offset, bool allowLiteralSubscripts = false)
    {
        if (string.IsNullOrEmpty(source) || offset < 0 || offset >= source.Length)
        {
            return null;
        }

        // Locate line bounds containing offset.
        var lineStart = offset;

        while (lineStart > 0 && source[lineStart - 1] != '\n' && source[lineStart - 1] != '\r')
        {
            lineStart--;
        }

        var lineEnd = offset;

        while (lineEnd < source.Length && source[lineEnd] != '\n' && source[lineEnd] != '\r')
        {
            lineEnd++;
        }

        if (IsInsideStringOrComment(source, lineStart, lineEnd, offset))
        {
            return null;
        }

        // Find the identifier token touching offset (or enclosing a literal subscript list when enabled).
        var probe = offset;

        if (!IsIdentPart(source[probe]))
        {
            if (probe > lineStart && IsIdentPart(source[probe - 1]))
            {
                probe--;
            }

            else if (
                allowLiteralSubscripts
                && TryFindIdentEndBeforeEnclosingLiteralSubscripts(source, lineStart, lineEnd, offset, out var identEnd)
            )
            {
                probe = identEnd - 1;
            }

            else
            {
                return null;
            }
        }

        var wordStart = probe;

        while (wordStart > lineStart && IsIdentPart(source[wordStart - 1]))
        {
            wordStart--;
        }

        var wordEnd = probe + 1;

        while (wordEnd < lineEnd && IsIdentPart(source[wordEnd]))
        {
            wordEnd++;
        }

        if (wordStart >= wordEnd || !IsIdentStart(source[wordStart]))
        {
            if (
                allowLiteralSubscripts
                && TryFindIdentEndBeforeEnclosingLiteralSubscripts(
                    source,
                    lineStart,
                    lineEnd,
                    offset,
                    out var identEndFromSubscript
                )
            )
            {
                wordEnd = identEndFromSubscript;
                wordStart = wordEnd - 1;

                while (wordStart > lineStart && IsIdentPart(source[wordStart - 1]))
                {
                    wordStart--;
                }

                if (wordStart >= wordEnd || !IsIdentStart(source[wordStart]))
                {
                    return null;
                }
            }

            else
            {
                return null;
            }
        }

        // Reject if immediately followed by '(' (skipping optional spaces), unless literal array
        // subscripts are explicitly allowed and the parentheses contain only integer literals.
        var after = wordEnd;

        while (after < lineEnd && (source[after] == ' ' || source[after] == '\t'))
        {
            after++;
        }

        if (after < lineEnd && source[after] == '(')
        {
            if (!allowLiteralSubscripts || !TryConsumeLiteralSubscripts(source, after, lineEnd, out var subEnd))
            {
                return null;
            }

            wordEnd = subEnd;
            after = wordEnd;

            while (after < lineEnd && (source[after] == ' ' || source[after] == '\t'))
            {
                after++;
            }
        }

        // Walk backwards across dotted member segments (e.g. ws.Name, obj.Sub.Value, or pts(1).X).
        var exprStart = wordStart;
        var segments = 1;

        while (exprStart > lineStart && source[exprStart - 1] == '.')
        {
            var prevEnd = exprStart - 1;

            if (allowLiteralSubscripts && prevEnd > lineStart && source[prevEnd - 1] == ')')
            {
                if (!TryRewindLiteralSubscripts(source, lineStart, prevEnd, out var beforeSubs))
                {
                    return null;
                }

                prevEnd = beforeSubs;
            }

            var prevStart = prevEnd;

            while (prevStart > lineStart && IsIdentPart(source[prevStart - 1]))
            {
                prevStart--;
            }

            if (prevStart == prevEnd || !IsIdentStart(source[prevStart]))
            {
                // Leading dot inside a With block (e.g. `.Name`) cannot be evaluated standalone.
                return null;
            }

            exprStart = prevStart;
            segments++;

            if (segments > MaxSegments)
            {
                return null;
            }
        }

        var exprLength = wordEnd - exprStart;

        if (exprLength <= 0 || exprLength > MaxExpressionLength)
        {
            return null;
        }

        var expression = source.Substring(exprStart, exprLength);

        // Reject statement-position parenthesis-less procedure or method calls (such as
        // `objconnection.Open`, `objconnection.Open connStr`, `rs.Close`, `Call DoWork`,
        // `If flag Then rs.Close`, or `x = 1: DoWork`) while keeping assignment targets
        // (`a = 1`, `ws.Name = "x"`) and prefix receivers before `.` (`ws` in `ws.Name = "x"`).
        var followedByDot = after < lineEnd && source[after] == '.';
        var followedByEquals = after < lineEnd && source[after] == '=';

        if (!followedByDot && !followedByEquals && IsStatementStart(source, lineStart, exprStart))
        {
            return null;
        }

        if (!IsSafeExpressionSyntax(expression, allowLiteralSubscripts))
        {
            return null;
        }

        return new Candidate(expression, exprStart, wordEnd);
    }

    /// <summary>
    /// Verifies that an extracted expression and its optional static analyzer hover metadata
    /// represent a safe value-bearing symbol rather than a callable procedure or declaration.
    /// </summary>
    public static bool IsSafeToEvaluate(
        string expression,
        string? staticSignature,
        string[]? staticDetails,
        bool allowLiteralSubscripts = false
    )
    {
        if (!IsSafeExpressionSyntax(expression, allowLiteralSubscripts))
        {
            return false;
        }

        if (!string.IsNullOrWhiteSpace(staticSignature))
        {
            var sig = staticSignature.Trim();

            if (NonValueSignatureRegex().IsMatch(sig))
            {
                return false;
            }
        }

        if (staticDetails is not null)
        {
            foreach (var detail in staticDetails)
            {
                if (
                    detail.StartsWith("Sub ", StringComparison.OrdinalIgnoreCase)
                    || detail.StartsWith("Function ", StringComparison.OrdinalIgnoreCase)
                    || detail.StartsWith("Method ", StringComparison.OrdinalIgnoreCase)
                    || detail.StartsWith("COM method", StringComparison.OrdinalIgnoreCase)
                    || detail.StartsWith("Built-in statement", StringComparison.OrdinalIgnoreCase)
                    || detail.StartsWith("Built-in function", StringComparison.OrdinalIgnoreCase)
                    || detail.StartsWith("VBA keyword", StringComparison.OrdinalIgnoreCase)
                )
                {
                    return false;
                }
            }
        }

        return true;
    }

    /// <summary>
    /// Formats raw Immediate-window output into a clean single-line data-tip value, or returns
    /// <see langword="null"/> if the output is empty or looks like a VBA error message.
    /// </summary>
    public static string? FormatLiveValue(string? rawOutput)
    {
        if (string.IsNullOrWhiteSpace(rawOutput))
        {
            return null;
        }

        var collapsed = rawOutput
            .Replace("\r\n", " ", StringComparison.Ordinal)
            .Replace('\r', ' ')
            .Replace('\n', ' ')
            .Trim();

        if (collapsed.Length == 0)
        {
            return null;
        }

        foreach (var fragment in ErrorFragments)
        {
            if (collapsed.Contains(fragment, StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }
        }

        if (collapsed.Length > MaxFormattedValueLength)
        {
            return string.Concat(collapsed.AsSpan(0, MaxFormattedValueLength - 1), "…");
        }

        return collapsed;
    }

    private static bool IsSafeExpressionSyntax(string expression, bool allowLiteralSubscripts = false)
    {
        if (string.IsNullOrEmpty(expression) || expression.Length > MaxExpressionLength)
        {
            return false;
        }

        var parts = expression.Split('.');

        if (parts.Length == 0 || parts.Length > MaxSegments)
        {
            return false;
        }

        for (var seg = 0; seg < parts.Length; seg++)
        {
            var rawPart = parts[seg];
            var part = rawPart;
            var openParen = rawPart.IndexOf('(');

            if (openParen >= 0)
            {
                if (!allowLiteralSubscripts)
                {
                    return false;
                }

                part = rawPart[..openParen].TrimEnd();

                if (
                    !TryConsumeLiteralSubscripts(rawPart, openParen, rawPart.Length, out var subEnd)
                    || subEnd != rawPart.Length
                )
                {
                    return false;
                }
            }

            if (part.Length == 0 || !IsIdentStart(part[0]))
            {
                return false;
            }

            for (var i = 1; i < part.Length; i++)
            {
                if (!IsIdentPart(part[i]))
                {
                    return false;
                }
            }

            // Block VBA keywords and statements as the root identifier, and mutating/action
            // COM or VBA method names after a dot (e.g. objconnection.Open, rs.Close, wb.Save),
            // while allowing safe properties after a dot (e.g. ws.Name, rs.State, rng.Width).
            if (seg == 0 && BlockedIdentifiers.Contains(part))
            {
                return false;
            }

            if (seg > 0 && (BlockedMemberNames.Contains(part) || openParen >= 0))
            {
                return false;
            }
        }

        return true;
    }

    private static bool TryConsumeLiteralSubscripts(string text, int start, int limit, out int end)
    {
        end = start;
        var pos = start;
        var groups = 0;

        while (pos < limit && text[pos] == '(')
        {
            pos++;
            var args = 0;

            while (true)
            {
                while (pos < limit && (text[pos] == ' ' || text[pos] == '\t'))
                {
                    pos++;
                }

                if (pos < limit && (text[pos] == '+' || text[pos] == '-'))
                {
                    pos++;
                }

                var digitStart = pos;

                while (pos < limit && char.IsAsciiDigit(text[pos]))
                {
                    pos++;
                }

                if (pos == digitStart || pos - digitStart > 9)
                {
                    return false;
                }

                args++;

                if (args > 8)
                {
                    return false;
                }

                while (pos < limit && (text[pos] == ' ' || text[pos] == '\t'))
                {
                    pos++;
                }

                if (pos < limit && text[pos] == ',')
                {
                    pos++;
                    continue;
                }

                if (pos < limit && text[pos] == ')')
                {
                    pos++;
                    break;
                }

                return false;
            }

            groups++;

            if (groups > 4)
            {
                return false;
            }
        }

        end = pos;
        return groups > 0;
    }

    private static bool TryRewindLiteralSubscripts(string text, int lineStart, int end, out int identEnd)
    {
        identEnd = end;
        var cur = end;

        while (cur > lineStart && text[cur - 1] == ')')
        {
            var open = cur - 2;

            while (open >= lineStart && text[open] != '(')
            {
                if (text[open] == ')')
                {
                    return false;
                }

                open--;
            }

            if (open < lineStart || !TryConsumeLiteralSubscripts(text, open, cur, out var consumed) || consumed != cur)
            {
                return false;
            }

            cur = open;
        }

        while (cur > lineStart && (text[cur - 1] == ' ' || text[cur - 1] == '\t'))
        {
            cur--;
        }

        identEnd = cur;
        return identEnd < end && identEnd > lineStart && IsIdentPart(text[identEnd - 1]);
    }

    private static bool TryFindIdentEndBeforeEnclosingLiteralSubscripts(
        string source,
        int lineStart,
        int lineEnd,
        int offset,
        out int identEnd
    )
    {
        identEnd = -1;
        var open = offset;

        while (open >= lineStart && source[open] != '(')
        {
            if (open < offset && source[open] == ')')
            {
                return false;
            }

            open--;
        }

        if (open < lineStart)
        {
            return false;
        }

        // Rewind across any earlier consecutive subscript groups (`grid(0)(1)`).
        var firstOpen = open;

        while (firstOpen > lineStart)
        {
            var prev = firstOpen;

            while (prev > lineStart && (source[prev - 1] == ' ' || source[prev - 1] == '\t'))
            {
                prev--;
            }

            if (prev > lineStart && source[prev - 1] == ')')
            {
                var earlier = prev - 2;

                while (earlier >= lineStart && source[earlier] != '(')
                {
                    if (source[earlier] == ')')
                    {
                        break;
                    }

                    earlier--;
                }

                if (earlier >= lineStart && source[earlier] == '(')
                {
                    firstOpen = earlier;
                    continue;
                }
            }

            break;
        }

        if (!TryConsumeLiteralSubscripts(source, firstOpen, lineEnd, out var subEnd) || offset >= subEnd)
        {
            return false;
        }

        var pos = firstOpen;

        while (pos > lineStart && (source[pos - 1] == ' ' || source[pos - 1] == '\t'))
        {
            pos--;
        }

        if (pos <= lineStart || !IsIdentPart(source[pos - 1]))
        {
            return false;
        }

        identEnd = pos;
        return true;
    }

    /// <summary>
    /// True when VBE7's Locals/Watches <c>Type</c> column names an allocated array with bounds
    /// (such as <c>Variant/Variant(0 to 0, 0 to 1)</c> or <c>Long(1 to 10)</c>), excluding
    /// unallocated dynamic arrays (<c>Variant()</c>) and non-array types (#636).
    /// </summary>
    public static bool IsAllocatedArrayDebuggerType(string? vbeType)
    {
        if (string.IsNullOrWhiteSpace(vbeType))
        {
            return false;
        }

        var open = vbeType.IndexOf('(');
        var close = vbeType.LastIndexOf(')');

        if (open < 0 || close <= open + 1)
        {
            return false;
        }

        var inside = vbeType
            .AsSpan(open + 1, close - open - 1)
            .Trim();
        return inside.Length > 0 && inside.Contains(" to ", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsInsideStringOrComment(string source, int lineStart, int lineEnd, int offset)
    {
        var inString = false;

        for (var i = lineStart; i < lineEnd; i++)
        {
            var ch = source[i];

            if (inString)
            {
                if (ch == '"')
                {
                    if (i + 1 < lineEnd && source[i + 1] == '"')
                    {
                        i++;
                        continue;
                    }

                    inString = false;
                }

                if (i == offset)
                {
                    return true;
                }

                continue;
            }

            if (ch == '"')
            {
                inString = true;

                if (i == offset)
                {
                    return true;
                }

                continue;
            }

            if (ch == '\'')
            {
                return offset >= i;
            }

            if (
                (ch == 'R' || ch == 'r')
                && i + 3 <= lineEnd
                && (source[i + 1] == 'e' || source[i + 1] == 'E')
                && (source[i + 2] == 'm' || source[i + 2] == 'M')
                && (i == lineStart || source[i - 1] == ' ' || source[i - 1] == '\t' || source[i - 1] == ':')
                && (i + 3 == lineEnd || source[i + 3] == ' ' || source[i + 3] == '\t')
            )
            {
                return offset >= i;
            }

            if (i == offset)
            {
                return false;
            }
        }

        return inString;
    }

    private static bool IsStatementStart(string source, int lineStart, int exprStart)
    {
        var prev = exprStart;

        while (prev > lineStart && (source[prev - 1] == ' ' || source[prev - 1] == '\t'))
        {
            prev--;
        }

        if (prev == lineStart)
        {
            return !PreviousLineEndsWithContinuation(source, lineStart);
        }

        // Statement separator or label colon (`x = 1: rs.Close`, `Done: rs.Close`).
        if (source[prev - 1] == ':')
        {
            return true;
        }

        // Leading VBA line number (`100 objconnection.Open`).
        var digitsStart = prev;

        while (digitsStart > lineStart && char.IsAsciiDigit(source[digitsStart - 1]))
        {
            digitsStart--;
        }

        if (digitsStart < prev)
        {
            var beforeDigits = digitsStart;

            while (beforeDigits > lineStart && (source[beforeDigits - 1] == ' ' || source[beforeDigits - 1] == '\t'))
            {
                beforeDigits--;
            }

            if (beforeDigits == lineStart)
            {
                return !PreviousLineEndsWithContinuation(source, lineStart);
            }
        }

        // Whole statement-introducing keywords: `Call`, `Then`, or `Else` (not preceded by `.`).
        if (IsIdentPart(source[prev - 1]))
        {
            var kwStart = prev;

            while (kwStart > lineStart && IsIdentPart(source[kwStart - 1]))
            {
                kwStart--;
            }

            if (kwStart == lineStart || source[kwStart - 1] != '.')
            {
                var kw = source.AsSpan(kwStart, prev - kwStart);

                if (
                    kw.Equals("Call", StringComparison.OrdinalIgnoreCase)
                    || kw.Equals("Then", StringComparison.OrdinalIgnoreCase)
                    || kw.Equals("Else", StringComparison.OrdinalIgnoreCase)
                )
                {
                    return true;
                }
            }
        }

        return false;
    }

    private static bool PreviousLineEndsWithContinuation(string source, int lineStart)
    {
        if (lineStart <= 0)
        {
            return false;
        }

        var prevEnd = lineStart;

        if (prevEnd > 0 && source[prevEnd - 1] == '\n')
        {
            prevEnd--;
        }

        if (prevEnd > 0 && source[prevEnd - 1] == '\r')
        {
            prevEnd--;
        }

        var prevStart = prevEnd;

        while (prevStart > 0 && source[prevStart - 1] != '\n' && source[prevStart - 1] != '\r')
        {
            prevStart--;
        }

        var tail = prevEnd;

        while (tail > prevStart && (source[tail - 1] == ' ' || source[tail - 1] == '\t'))
        {
            tail--;
        }

        if (tail - prevStart < 2 || source[tail - 1] != '_')
        {
            return false;
        }

        var beforeUnderscore = source[tail - 2];

        if (beforeUnderscore != ' ' && beforeUnderscore != '\t')
        {
            return false;
        }

        return !IsInsideStringOrComment(source, prevStart, prevEnd, tail - 1);
    }

    private static bool IsIdentStart(char ch) => ch == '_' || char.IsLetter(ch);

    private static bool IsIdentPart(char ch) => ch == '_' || char.IsLetterOrDigit(ch);

    [GeneratedRegex(
        @"^(?:(?:Public|Private|Friend|Global|Static|Declare|PtrSafe)\s+)*(?:Sub|Function|Method|Event|Type|Enum|Class|Module|Interface|Attribute|Library|Keyword|Property\s+(?:Let|Set))\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex NonValueSignatureRegex();

    [GeneratedRegex(
        @"^(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+(?<name>[\p{L}_][\p{L}\p{N}\p{M}_]*)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex ProcHeaderNameRegex();

    [GeneratedRegex(
        @"^(?:(?:\d+|[\p{L}_][\p{L}\p{N}\p{M}_]*:(?!=))\s*)?End\s+(?:Sub|Function|Property)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex ProcEndLineRegex();

    [GeneratedRegex(
        @":(?!=)\s*(?:(?:\d+|[\p{L}_][\p{L}\p{N}\p{M}_]*:(?!=))\s*)?End\s+(?:Sub|Function|Property)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex InlineProcEndLineRegex();

    [GeneratedRegex(
        @"^(?:(?:Public|Private|Friend|Global)\s+)?(?:Declare\s+(?:PtrSafe\s+)?)?(?:Sub|Function|Property\s+(?:Get|Let|Set)|Event|Type|Enum)\s+(?<name>[\p{L}_][\p{L}\p{N}\p{M}_]*)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex ModuleNamedHeaderRegex();

    [GeneratedRegex(
        @"^(?<kw>Dim|Static|Const)\s+(?<rest>.+)$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex LocalDeclPrefixRegex();

    [GeneratedRegex(
        @"^(?:#Const\s+|(?:(?:Public|Private|Global|Dim|Static)\s+)?Const\s+|(?:Public|Private|Global|Dim|Static)\s+)(?<rest>.+)$",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex ModuleVarOrConstDeclRegex();

    [GeneratedRegex(@"^Type\s+[\p{L}_][\p{L}\p{N}\p{M}_]*\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex TypeBlockStartRegex();

    [GeneratedRegex(@"^End\s+Type\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex TypeBlockEndRegex();

    [GeneratedRegex(
        @"^(?:(?:Public|Private)\s+)?Enum\s+[\p{L}_][\p{L}\p{N}\p{M}_]*\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex EnumBlockStartRegex();

    [GeneratedRegex(@"^End\s+Enum\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex EnumBlockEndRegex();

    /// <summary>Returns the leading identifier before the first dot or subscript in a hover expression.</summary>
    public static string RootIdentifier(string expression)
    {
        if (string.IsNullOrEmpty(expression))
        {
            return string.Empty;
        }

        var dot = expression.IndexOf('.');
        var head = dot >= 0 ? expression[..dot] : expression;
        var paren = head.IndexOf('(');
        return (paren >= 0 ? head[..paren] : head).Trim();
    }

    /// <summary>
    /// Returns the name of the procedure enclosing <paramref name="offset"/> in <paramref name="source"/>,
    /// or <see langword="null"/> when the offset is outside all procedures.
    /// </summary>
    public static string? EnclosingProcedureName(string? source, int offset)
    {
        if (string.IsNullOrEmpty(source) || offset < 0)
        {
            return null;
        }

        var clamped = Math.Min(offset, source.Length);
        var line = 1;

        for (var i = 0; i < clamped; i++)
        {
            if (source[i] == '\n')
            {
                line++;
            }

            else if (source[i] == '\r')
            {
                line++;

                if (i + 1 < clamped && source[i + 1] == '\n')
                {
                    i++;
                }
            }
        }

        return EnclosingProcedureNameAtLine(source, line);
    }

    /// <summary>
    /// Returns the name of the procedure enclosing 1-based <paramref name="oneBasedLine"/> in
    /// <paramref name="source"/>, or <see langword="null"/> when outside all procedures.
    /// </summary>
    public static string? EnclosingProcedureNameAtLine(string? source, int oneBasedLine)
    {
        if (string.IsNullOrEmpty(source) || oneBasedLine < 1)
        {
            return null;
        }

        var lines = SplitLines(source);

        if (oneBasedLine > lines.Length)
        {
            return null;
        }

        string? currentProc = null;
        var inHeaderContinuation = false;

        for (var i = 0; i < oneBasedLine; i++)
        {
            var line = lines[i];
            var stripped = StripCodeLine(line);

            if (inHeaderContinuation)
            {
                inHeaderContinuation = LineEndsWithContinuation(line);

                if (i == oneBasedLine - 1)
                {
                    return currentProc;
                }

                if (!inHeaderContinuation && InlineProcEndLineRegex().IsMatch(stripped))
                {
                    currentProc = null;
                }

                continue;
            }

            if (currentProc is null)
            {
                var headerMatch = MatchProcedureHeader(stripped);

                if (headerMatch is not null)
                {
                    currentProc = headerMatch;
                    inHeaderContinuation = LineEndsWithContinuation(line);

                    if (i == oneBasedLine - 1)
                    {
                        return currentProc;
                    }

                    if (!inHeaderContinuation && InlineProcEndLineRegex().IsMatch(stripped))
                    {
                        currentProc = null;
                    }
                }

                continue;
            }

            if (i == oneBasedLine - 1)
            {
                return currentProc;
            }

            if (ProcEndLineRegex().IsMatch(stripped) || InlineProcEndLineRegex().IsMatch(stripped))
            {
                currentProc = null;
            }
        }

        return currentProc;
    }

    /// <summary>
    /// True when <paramref name="identifier"/> is the procedure's own name, one of its parameters,
    /// or declared locally inside <paramref name="procedureName"/> via <c>Dim</c>, <c>Static</c>,
    /// or (when <paramref name="includeConst"/> is true) <c>Const</c>.
    /// </summary>
    public static bool IsDeclaredLocallyInProcedure(
        string? source,
        string? procedureName,
        string identifier,
        bool includeConst = true
    )
    {
        if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(procedureName) || string.IsNullOrEmpty(identifier))
        {
            return false;
        }

        if (string.Equals(procedureName, identifier, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        var lines = SplitLines(source);

        for (var i = 0; i < lines.Length; i++)
        {
            var stripped = StripCodeLine(lines[i]);
            var headerName = MatchProcedureHeader(stripped);

            if (!string.Equals(headerName, procedureName, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            // Collect full header (handling multi-line `_` continuations) to inspect parameters.
            var headerBuilder = new System.Text.StringBuilder(stripped);
            var headerEnd = i;

            while (LineEndsWithContinuation(lines[headerEnd]) && headerEnd + 1 < lines.Length)
            {
                if (headerBuilder.Length > 0 && headerBuilder[^1] == '_')
                {
                    headerBuilder.Length--;
                }

                headerEnd++;
                headerBuilder
                    .Append(' ')
                    .Append(StripCodeLine(lines[headerEnd]));
            }

            var fullHeader = headerBuilder.ToString();

            if (HeaderDeclaresParameter(fullHeader, identifier))
            {
                return true;
            }

            if (InlineProcEndLineRegex().IsMatch(fullHeader))
            {
                continue;
            }

            // Walk procedure body lines until End Sub/Function/Property.
            for (
                var body = headerEnd + 1;
                body < lines.Length;
                body++
            )
            {
                var bodyBuilder = new System.Text.StringBuilder(StripCodeLine(lines[body]));

                while (LineEndsWithContinuation(lines[body]) && body + 1 < lines.Length)
                {
                    if (bodyBuilder.Length > 0 && bodyBuilder[^1] == '_')
                    {
                        bodyBuilder.Length--;
                    }

                    body++;
                    bodyBuilder
                        .Append(' ')
                        .Append(StripCodeLine(lines[body]));
                }

                var statementLine = bodyBuilder
                    .ToString()
                    .Trim();

                if (ProcEndLineRegex().IsMatch(statementLine))
                {
                    break;
                }

                if (BodyStatementDeclaresLocal(statementLine, identifier, includeConst))
                {
                    return true;
                }

                if (InlineProcEndLineRegex().IsMatch(statementLine))
                {
                    break;
                }
            }
        }

        return false;
    }

    /// <summary>
    /// True when <paramref name="identifier"/> is declared at module scope (variables, constants,
    /// <c>#Const</c>, <c>Enum</c> types or members, <c>Type</c> names, <c>Declare</c>, <c>Event</c>,
    /// or procedures) in <paramref name="source"/>.
    /// </summary>
    public static bool IsDeclaredAtModuleScope(string? source, string identifier)
    {
        if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(identifier))
        {
            return false;
        }

        var lines = SplitLines(source);
        var inProcedure = false;
        var inTypeBlock = false;
        var inEnumBlock = false;

        for (var i = 0; i < lines.Length; i++)
        {
            var builder = new System.Text.StringBuilder(StripCodeLine(lines[i]));
            var startLine = i;

            while (LineEndsWithContinuation(lines[i]) && i + 1 < lines.Length)
            {
                if (builder.Length > 0 && builder[^1] == '_')
                {
                    builder.Length--;
                }

                i++;
                builder
                    .Append(' ')
                    .Append(StripCodeLine(lines[i]));
            }

            var stripped = builder
                .ToString()
                .Trim();

            if (stripped.Length == 0)
            {
                continue;
            }

            if (inProcedure)
            {
                if (ProcEndLineRegex().IsMatch(stripped) || InlineProcEndLineRegex().IsMatch(stripped))
                {
                    inProcedure = false;
                }

                continue;
            }

            if (inTypeBlock)
            {
                if (TypeBlockEndRegex().IsMatch(stripped))
                {
                    inTypeBlock = false;
                }

                continue;
            }

            if (inEnumBlock)
            {
                if (EnumBlockEndRegex().IsMatch(stripped))
                {
                    inEnumBlock = false;
                    continue;
                }

                foreach (var part in SplitStatementColons(stripped))
                {
                    var trimmed = part.Trim();
                    var memberName = LeadingIdentifier(trimmed);

                    if (
                        memberName is not null
                            && string.Equals(memberName, identifier, StringComparison.OrdinalIgnoreCase)
                    )
                    {
                        return true;
                    }
                }

                continue;
            }

            if (MatchProcedureHeader(stripped) is { } procName)
            {
                if (string.Equals(procName, identifier, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }

                if (!InlineProcEndLineRegex().IsMatch(stripped))
                {
                    inProcedure = true;
                }

                continue;
            }

            var namedMatch = ModuleNamedHeaderRegex().Match(stripped);

            if (namedMatch.Success)
            {
                if (string.Equals(namedMatch.Groups["name"].Value, identifier, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }

                if (TypeBlockStartRegex().IsMatch(stripped))
                {
                    inTypeBlock = true;
                }

                else if (EnumBlockStartRegex().IsMatch(stripped))
                {
                    inEnumBlock = true;
                }

                continue;
            }

            foreach (var part in SplitStatementColons(stripped))
            {
                var trimmed = part.Trim();

                if (trimmed.Length == 0)
                {
                    continue;
                }

                var varMatch = ModuleVarOrConstDeclRegex().Match(trimmed);

                if (
                    varMatch.Success
                    && !ProcHeaderNameRegex().IsMatch(trimmed)
                    && !ModuleNamedHeaderRegex().IsMatch(trimmed)
                    && DeclaratorListContains(varMatch.Groups["rest"].Value, identifier)
                )
                {
                    return true;
                }
            }

            _ = startLine;
        }

        return false;
    }

    /// <summary>
    /// True when <paramref name="identifier"/> was newly declared in deferred Break Mode edits
    /// (locally in <paramref name="pausedProcedure"/> or at module scope in the active or another
    /// pending module) and does not yet exist in the native VBE baseline (#607).
    /// </summary>
    public static bool IsIntroducedOnlyInDeferredEdits(
        string identifier,
        string? pausedProcedure,
        string? currentModuleEdited,
        string? currentModuleBaseline,
        IEnumerable<(string Edited, string? Baseline)>? otherPendingModules = null
    )
    {
        if (string.IsNullOrEmpty(identifier))
        {
            return false;
        }

        if (
            currentModuleEdited is not null
            && currentModuleBaseline is not null
            && !string.Equals(currentModuleEdited, currentModuleBaseline, StringComparison.Ordinal)
        )
        {
            if (
                !string.IsNullOrEmpty(pausedProcedure)
                && IsDeclaredLocallyInProcedure(currentModuleEdited, pausedProcedure, identifier, includeConst: true)
                && !IsDeclaredLocallyInProcedure(currentModuleBaseline, pausedProcedure, identifier, includeConst: true)
            )
            {
                return true;
            }

            if (
                IsDeclaredAtModuleScope(currentModuleEdited, identifier)
                && !IsDeclaredAtModuleScope(currentModuleBaseline, identifier)
            )
            {
                return true;
            }
        }

        if (otherPendingModules is not null)
        {
            foreach (var (edited, baseline) in otherPendingModules)
            {
                if (
                    baseline is not null
                        && !string.Equals(edited, baseline, StringComparison.Ordinal)
                        && IsDeclaredAtModuleScope(edited, identifier)
                        && !IsDeclaredAtModuleScope(baseline, identifier)
                )
                {
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>
    /// Determines whether Break Mode hover may safely fall back to VBE7's Immediate window
    /// (<c>? expr</c>) without implicitly allocating an unbound <c>Variant</c> local in the
    /// paused stack frame and poisoning subsequent Edit-and-Continue writes (#607).
    /// </summary>
    public static bool CanEvaluateBreakHoverInImmediate(
        string expression,
        string? hoveredSource,
        int hoverOffset,
        string? nativeBaseline,
        string? pausedProcedure,
        bool hasStaticAnalysis,
        string? staticSignature,
        string[]? staticDetails,
        bool hasLocalsSnapshot,
        bool isBoundInNativeLocals,
        IEnumerable<(string Edited, string? Baseline)>? otherPendingModules = null
    )
    {
        var root = RootIdentifier(expression);

        if (string.IsNullOrEmpty(root))
        {
            return false;
        }

        var hoveredProc = EnclosingProcedureName(hoveredSource, hoverOffset);

        // Never evaluate a local variable or parameter belonging to a different procedure in the
        // same module: VBE7's Immediate window runs in pausedProcedure's scope and would either
        // read an unrelated same-named local or allocate a phantom Variant local in pausedProcedure.
        if (
            !string.IsNullOrEmpty(hoveredProc)
            && !string.IsNullOrEmpty(pausedProcedure)
            && !string.Equals(hoveredProc, pausedProcedure, StringComparison.OrdinalIgnoreCase)
        )
        {
            if (
                IsDeclaredLocallyInProcedure(hoveredSource, hoveredProc, root, includeConst: true)
                || IsLocalOrParameterDetail(staticDetails)
            )
            {
                return false;
            }
        }

        if (isBoundInNativeLocals || root.Equals("Me", StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        var targetProc = pausedProcedure ?? hoveredProc;

        if (IsIntroducedOnlyInDeferredEdits(root, targetProc, hoveredSource, nativeBaseline, otherPendingModules))
        {
            return false;
        }

        // Every bound non-Const local variable and parameter of the active stack frame appears at
        // Depth 0 in VBE7's Locals window. If Locals has been read and root is missing from it,
        // evaluating `? root` in Immediate would allocate an implicit Variant local in the frame.
        if (
            hasLocalsSnapshot
            && ((!string.IsNullOrEmpty(targetProc)
                && IsDeclaredLocallyInProcedure(hoveredSource, targetProc, root, includeConst: false))
                || IsNonConstLocalOrParameterDetail(staticDetails))
        )
        {
            return false;
        }

        // When Option Explicit is omitted and the user typed an implicit local variable in
        // deferred Break Mode edits (`bonus = 5` without `Dim`), block Immediate evaluation if
        // the identifier does not exist in the native baseline and is not a module/typelib symbol.
        if (
            nativeBaseline is not null
            && hoveredSource is not null
            && !string.Equals(nativeBaseline, hoveredSource, StringComparison.Ordinal)
            && !IdentifierAppearsInSource(nativeBaseline, root)
            && !IsModuleOrExternalSymbol(staticSignature, staticDetails, hoveredSource, root)
        )
        {
            return false;
        }

        if (hasStaticAnalysis)
        {
            if (string.IsNullOrWhiteSpace(staticSignature) && (staticDetails is null || staticDetails.Length == 0))
            {
                return false;
            }

            return true;
        }

        var checkSource = nativeBaseline ?? hoveredSource;
        return IdentifierAppearsInSource(checkSource, root);
    }

    /// <summary>
    /// Scans an Immediate-window command line for any root identifier that was newly declared only
    /// in an unapplied deferred module (not yet present in native VBE7 or bound locals), so XLIDE
    /// can explain why it cannot run yet instead of letting VBE7 allocate a phantom local (#607).
    /// </summary>
    public static (string Identifier, string Module)? FirstDeferredOnlyIdentifierInImmediateLine(
        string? line,
        string? pausedModule,
        string? pausedProcedure,
        IReadOnlyList<(string Module, string Edited, string? Baseline)>? unappliedModules,
        ISet<string>? boundLocals
    ) =>
        FirstDeferredOnlyIdentifierInImmediateLine(
            line,
            pausedModule,
            pausedProject: null,
            pausedProcedure,
            unappliedModules is null
                ? null
                : [.. unappliedModules.Select(e => (e.Module, (string?)null, e.Edited, e.Baseline))],
            boundLocals
        );

    /// <summary>
    /// Project-aware overload of <see cref="FirstDeferredOnlyIdentifierInImmediateLine(string?, string?, string?, IReadOnlyList{ValueTuple{string, string, string?}}?, ISet{string}?)"/>
    /// that distinguishes identically named modules (such as <c>Module1</c>) across multiple open workbooks (#607).
    /// </summary>
    public static (string Identifier, string Module)? FirstDeferredOnlyIdentifierInImmediateLine(
        string? line,
        string? pausedModule,
        string? pausedProject,
        string? pausedProcedure,
        IReadOnlyList<(string Module, string? Project, string Edited, string? Baseline)>? unappliedModules,
        ISet<string>? boundLocals
    )
    {
        if (string.IsNullOrWhiteSpace(line) || unappliedModules is not { Count: > 0 })
        {
            return null;
        }

        var stripped = StripCodeLine(line);

        for (var i = 0; i < stripped.Length; i++)
        {
            if (!IsIdentStart(stripped[i]))
            {
                continue;
            }

            var start = i;

            while (i + 1 < stripped.Length && IsIdentPart(stripped[i + 1]))
            {
                i++;
            }

            var ident = stripped.Substring(start, i - start + 1);

            // Member access after `.` or `!` or named argument `ident:=` is not a standalone root symbol.
            var prev = start - 1;

            while (prev >= 0 && (stripped[prev] == ' ' || stripped[prev] == '\t'))
            {
                prev--;
            }

            if (prev >= 0 && (stripped[prev] == '.' || stripped[prev] == '!'))
            {
                continue;
            }

            var next = i + 1;

            while (next < stripped.Length && (stripped[next] == ' ' || stripped[next] == '\t'))
            {
                next++;
            }

            if (next + 1 < stripped.Length && stripped[next] == ':' && stripped[next + 1] == '=')
            {
                continue;
            }

            if (
                BlockedIdentifiers.Contains(ident)
                || ident.Equals("Me", StringComparison.OrdinalIgnoreCase)
                || (boundLocals?.Contains(ident) == true)
            )
            {
                continue;
            }

            foreach (var entry in unappliedModules)
            {
                if (entry.Baseline is null || string.Equals(entry.Edited, entry.Baseline, StringComparison.Ordinal))
                {
                    continue;
                }

                var samePausedProject = pausedProject is null
                    || entry.Project is null
                    || string.Equals(entry.Project, pausedProject, StringComparison.OrdinalIgnoreCase);

                if (
                    !string.IsNullOrEmpty(pausedModule)
                    && !string.IsNullOrEmpty(pausedProcedure)
                    && samePausedProject
                    && string.Equals(entry.Module, pausedModule, StringComparison.OrdinalIgnoreCase)
                    && IsDeclaredLocallyInProcedure(entry.Edited, pausedProcedure, ident, includeConst: true)
                    && !IsDeclaredLocallyInProcedure(entry.Baseline, pausedProcedure, ident, includeConst: true)
                )
                {
                    return (ident, entry.Module);
                }

                if (
                    samePausedProject
                    && IsDeclaredAtModuleScope(entry.Edited, ident)
                    && !IsDeclaredAtModuleScope(entry.Baseline, ident)
                )
                {
                    return (ident, entry.Module);
                }
            }
        }

        return null;
    }

    private static string[] SplitLines(string text) =>
        text.Length == 0
            ? []
            : text
                .Replace("\r\n", "\n", StringComparison.Ordinal)
                .Replace('\r', '\n')
                .Split('\n');

    private static bool LineEndsWithContinuation(string line)
    {
        var trimmed = line.TrimEnd();
        return trimmed.Length >= 2 && trimmed[^1] == '_' && (trimmed[^2] == ' ' || trimmed[^2] == '\t');
    }

    private static string StripCodeLine(string line)
    {
        if (line.Length == 0)
        {
            return string.Empty;
        }

        var inString = false;
        var chars = new char[line.Length];
        var len = 0;

        for (var i = 0; i < line.Length; i++)
        {
            var ch = line[i];

            if (inString)
            {
                if (ch == '"')
                {
                    if (i + 1 < line.Length && line[i + 1] == '"')
                    {
                        chars[len++] = ' ';
                        i++;
                    }

                    else
                    {
                        inString = false;
                    }
                }

                chars[len++] = ' ';
                continue;
            }

            if (ch == '"')
            {
                inString = true;
                chars[len++] = ' ';
                continue;
            }

            if (ch == '\'')
            {
                break;
            }

            if (
                (ch == 'R' || ch == 'r')
                && i + 3 <= line.Length
                && (line[i + 1] == 'e' || line[i + 1] == 'E')
                && (line[i + 2] == 'm' || line[i + 2] == 'M')
                && (i == 0
                    || line[i - 1] == ' '
                    || line[i - 1] == '\t'
                    || (line[i - 1] == ':' && !(i >= 1 && i < line.Length - 1 && line[i] == '=')))
                && (i + 3 == line.Length || line[i + 3] == ' ' || line[i + 3] == '\t')
            )
            {
                break;
            }

            chars[len++] = ch;
        }

        return new string(chars, 0, len).Trim();
    }

    private static string? MatchProcedureHeader(string strippedLine)
    {
        foreach (var part in SplitStatementColons(strippedLine))
        {
            var trimmed = StripLeadingLabel(part.Trim());
            var match = ProcHeaderNameRegex().Match(trimmed);

            if (match.Success)
            {
                return match.Groups["name"].Value;
            }
        }

        return null;
    }

    private static bool HeaderDeclaresParameter(string fullHeader, string identifier)
    {
        var openParen = fullHeader.IndexOf('(');

        if (openParen < 0)
        {
            return false;
        }

        var depth = 0;
        var closeParen = -1;

        for (var i = openParen; i < fullHeader.Length; i++)
        {
            if (fullHeader[i] == '(')
            {
                depth++;
            }

            else if (fullHeader[i] == ')')
            {
                depth--;

                if (depth == 0)
                {
                    closeParen = i;
                    break;
                }
            }
        }

        if (closeParen <= openParen + 1)
        {
            return false;
        }

        var paramSlice = fullHeader.Substring(openParen + 1, closeParen - openParen - 1);

        foreach (var rawParam in SplitTopLevelCommas(paramSlice))
        {
            var cur = rawParam.Trim();

            while (cur.Length > 0)
            {
                var word = LeadingIdentifier(cur);

                if (word is null)
                {
                    break;
                }

                if (
                    word.Equals("Optional", StringComparison.OrdinalIgnoreCase)
                    || word.Equals("ByVal", StringComparison.OrdinalIgnoreCase)
                    || word.Equals("ByRef", StringComparison.OrdinalIgnoreCase)
                    || word.Equals("ParamArray", StringComparison.OrdinalIgnoreCase)
                )
                {
                    cur = cur[word.Length..].TrimStart();
                    continue;
                }

                if (string.Equals(word, identifier, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }

                break;
            }
        }

        return false;
    }

    private static bool BodyStatementDeclaresLocal(string statementLine, string identifier, bool includeConst)
    {
        foreach (var rawPart in SplitStatementColons(statementLine))
        {
            var part = StripLeadingLabel(rawPart.Trim());

            if (part.Length == 0)
            {
                continue;
            }

            if (SingleSegmentDeclaresLocal(part, identifier, includeConst))
            {
                return true;
            }
        }

        return false;
    }

    private static bool SingleSegmentDeclaresLocal(string segment, string identifier, bool includeConst)
    {
        var match = LocalDeclPrefixRegex().Match(segment);

        if (match.Success)
        {
            var kw = match.Groups["kw"].Value;

            if (!includeConst && kw.Equals("Const", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            return DeclaratorListContains(match.Groups["rest"].Value, identifier);
        }

        // Handle single-line `If cond Then Dim z As Long [Else Dim w As Long]`.
        var thenIdx = IndexOfWholeKeyword(segment, "Then");

        if (thenIdx >= 0)
        {
            var afterThen = segment[(thenIdx + 4)..].Trim();

            if (afterThen.Length > 0)
            {
                var elseIdx = IndexOfWholeKeyword(afterThen, "Else");

                if (elseIdx >= 0)
                {
                    return BodyStatementDeclaresLocal(afterThen[..elseIdx], identifier, includeConst)
                        || BodyStatementDeclaresLocal(afterThen[(elseIdx + 4)..], identifier, includeConst);
                }

                return BodyStatementDeclaresLocal(afterThen, identifier, includeConst);
            }
        }

        return false;
    }

    private static int IndexOfWholeKeyword(string text, string keyword)
    {
        var idx = 0;

        while (idx <= text.Length - keyword.Length)
        {
            var found = text.IndexOf(keyword, idx, StringComparison.OrdinalIgnoreCase);

            if (found < 0)
            {
                return -1;
            }

            var beforeOk = found == 0 || !IsIdentPart(text[found - 1]);
            var afterPos = found + keyword.Length;
            var afterOk = afterPos == text.Length || !IsIdentPart(text[afterPos]);

            if (beforeOk && afterOk)
            {
                return found;
            }

            idx = found + 1;
        }

        return -1;
    }

    private static bool DeclaratorListContains(string rest, string identifier)
    {
        foreach (var rawDecl in SplitTopLevelCommas(rest))
        {
            var cur = rawDecl.Trim();

            if (
                cur.StartsWith("WithEvents", StringComparison.OrdinalIgnoreCase)
                && cur.Length > 10
                && !IsIdentPart(cur[10])
            )
            {
                cur = cur[10..].TrimStart();
            }

            var name = LeadingIdentifier(cur);

            if (name is not null && string.Equals(name, identifier, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private static List<string> SplitTopLevelCommas(string text)
    {
        var parts = new List<string>(2);
        var depth = 0;
        var start = 0;

        for (var i = 0; i < text.Length; i++)
        {
            var ch = text[i];

            if (ch == '(')
            {
                depth++;
            }

            else if (ch == ')' && depth > 0)
            {
                depth--;
            }

            else if (ch == ',' && depth == 0)
            {
                parts.Add(text[start..i]);
                start = i + 1;
            }
        }

        parts.Add(text[start..]);
        return parts;
    }

    private static List<string> SplitStatementColons(string code)
    {
        var parts = new List<string>(2);
        var start = 0;

        for (var i = 0; i < code.Length; i++)
        {
            if (code[i] != ':')
            {
                continue;
            }

            if (i + 1 < code.Length && code[i + 1] == '=')
            {
                i++;
                continue;
            }

            parts.Add(code[start..i]);
            start = i + 1;
        }

        parts.Add(code[start..]);
        return parts;
    }

    private static string StripLeadingLabel(string segment)
    {
        var cur = segment;

        while (cur.Length > 0)
        {
            if (char.IsAsciiDigit(cur[0]))
            {
                var d = 0;

                while (d < cur.Length && char.IsAsciiDigit(cur[d]))
                {
                    d++;
                }

                if (d < cur.Length && (cur[d] == ' ' || cur[d] == '\t'))
                {
                    cur = cur[d..].TrimStart();
                    continue;
                }

                break;
            }

            var ident = LeadingIdentifier(cur);

            if (
                ident is not null
                    && cur.Length > ident.Length
                    && cur[ident.Length] == ':'
                    && !(cur.Length > ident.Length + 1 && cur[ident.Length + 1] == '=')
                    && !BlockedIdentifiers.Contains(ident)
            )
            {
                cur = cur[(ident.Length + 1)..].TrimStart();
                continue;
            }

            break;
        }

        return cur;
    }

    private static string? LeadingIdentifier(string text)
    {
        if (text.Length == 0 || !IsIdentStart(text[0]))
        {
            return null;
        }

        var end = 1;

        while (end < text.Length && IsIdentPart(text[end]))
        {
            end++;
        }

        return text[..end];
    }

    private static bool IsLocalOrParameterDetail(string[]? details)
    {
        if (details is null)
        {
            return false;
        }

        foreach (var detail in details)
        {
            if (
                detail.StartsWith("Local ", StringComparison.OrdinalIgnoreCase)
                || detail.StartsWith("Parameter ", StringComparison.OrdinalIgnoreCase)
                || detail.StartsWith("Implicit ", StringComparison.OrdinalIgnoreCase)
            )
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsNonConstLocalOrParameterDetail(string[]? details)
    {
        if (details is null)
        {
            return false;
        }

        foreach (var detail in details)
        {
            if (
                (detail.StartsWith("Local ", StringComparison.OrdinalIgnoreCase)
                    && !detail.Contains("constant", StringComparison.OrdinalIgnoreCase))
                || detail.StartsWith("Parameter ", StringComparison.OrdinalIgnoreCase)
                || detail.StartsWith("Implicit ", StringComparison.OrdinalIgnoreCase)
            )
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsModuleOrExternalSymbol(
        string? staticSignature,
        string[]? staticDetails,
        string hoveredSource,
        string root
    )
    {
        if (IsDeclaredAtModuleScope(hoveredSource, root))
        {
            return true;
        }

        if (!string.IsNullOrWhiteSpace(staticSignature))
        {
            var sig = staticSignature.TrimStart();

            if (
                sig.StartsWith("Public ", StringComparison.OrdinalIgnoreCase)
                || sig.StartsWith("Private ", StringComparison.OrdinalIgnoreCase)
                || sig.StartsWith("Global ", StringComparison.OrdinalIgnoreCase)
                || sig.StartsWith("Friend ", StringComparison.OrdinalIgnoreCase)
                || sig.StartsWith("Property ", StringComparison.OrdinalIgnoreCase)
                || sig.StartsWith("Const ", StringComparison.OrdinalIgnoreCase)
            )
            {
                return true;
            }
        }

        if (staticDetails is not null)
        {
            foreach (var detail in staticDetails)
            {
                if (
                    detail.Contains("Property", StringComparison.OrdinalIgnoreCase)
                    || detail.Contains("Module variable", StringComparison.OrdinalIgnoreCase)
                    || detail.Contains("Global", StringComparison.OrdinalIgnoreCase)
                    || detail.Contains("Constant", StringComparison.OrdinalIgnoreCase)
                    || detail.Contains("Enum", StringComparison.OrdinalIgnoreCase)
                    || detail.Contains('.', StringComparison.Ordinal)
                )
                {
                    return true;
                }
            }
        }

        return false;
    }

    private static bool IdentifierAppearsInSource(string? source, string identifier)
    {
        if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(identifier))
        {
            return false;
        }

        var idx = 0;

        while (idx <= source.Length - identifier.Length)
        {
            var found = source.IndexOf(identifier, idx, StringComparison.OrdinalIgnoreCase);

            if (found < 0)
            {
                return false;
            }

            var beforeOk = found == 0 || !IsIdentPart(source[found - 1]);
            var afterPos = found + identifier.Length;
            var afterOk = afterPos == source.Length || !IsIdentPart(source[afterPos]);

            if (beforeOk && afterOk)
            {
                return true;
            }

            idx = found + 1;
        }

        return false;
    }

    /// <summary>
    /// True when a native VBE7 Locals <paramref name="snapshotContext"/> (such as
    /// <c>Book1.xlsm.ReadSQLData.CallerChain636</c>) matches the requested
    /// <paramref name="module"/> and <paramref name="pausedProcedure"/> (or is blank/unstructured),
    /// preventing stale cross-frame Locals rows from answering hover right after a Call Stack switch (#636).
    /// </summary>
    public static bool LocalsContextMatchesFrame(string? snapshotContext, string module, string? pausedProcedure)
    {
        if (string.IsNullOrWhiteSpace(snapshotContext) || string.IsNullOrWhiteSpace(module))
        {
            return true;
        }

        var parts = snapshotContext.Split('.', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

        if (parts.Length < 2)
        {
            return true;
        }

        var snapModule = parts[^2];
        var snapProcedure = parts[^1];

        if (!string.Equals(snapModule, module.Trim(), StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        if (
            !string.IsNullOrWhiteSpace(pausedProcedure)
            && !string.Equals(snapProcedure, pausedProcedure.Trim(), StringComparison.OrdinalIgnoreCase)
        )
        {
            return false;
        }

        return true;
    }

    /// <summary>
    /// True when a Watch root row's <c>Context</c> cell matches the paused/viewed frame
    /// (<paramref name="module"/> and <paramref name="pausedProcedure"/>), accounting for VBE7's
    /// localized wildcard scopes (<c>(All Procedures)</c>, <c>(All Modules)</c>, fullwidth
    /// parentheses) and 1-segment module-wide contexts (#636).
    /// </summary>
    public static bool WatchContextMatchesFrame(string? watchContext, string module, string? pausedProcedure)
    {
        if (string.IsNullOrWhiteSpace(watchContext) || string.IsNullOrWhiteSpace(module))
        {
            return true;
        }

        static bool IsWildcardSegment(string segment) =>
            (segment.StartsWith('(') && segment.EndsWith(')')) || (segment.StartsWith('（') && segment.EndsWith('）'));

        var parts = watchContext.Split('.', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

        if (parts.Length == 0)
        {
            return true;
        }

        if (parts.Length == 1)
        {
            var onlyMod = parts[0];
            return IsWildcardSegment(onlyMod)
                || string.Equals(onlyMod, module.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        var watchMod = parts[^2];
        var watchProc = parts[^1];
        var modMatches = IsWildcardSegment(watchMod)
            || string.Equals(watchMod, module.Trim(), StringComparison.OrdinalIgnoreCase);
        var procMatches = string.IsNullOrWhiteSpace(pausedProcedure)
            || IsWildcardSegment(watchProc)
            || string.Equals(watchProc, pausedProcedure.Trim(), StringComparison.OrdinalIgnoreCase);
        return modMatches && procMatches;
    }
}
