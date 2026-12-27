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
    /// Extracts the hovered identifier or dotted member chain at <paramref name="offset"/> in
    /// <paramref name="source"/>, or returns <see langword="null"/> if the offset is not on a
    /// safe evaluable expression.
    /// </summary>
    public static Candidate? ExtractCandidate(string source, int offset)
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

        // Find the identifier token touching offset.
        var probe = offset;

        if (!IsIdentPart(source[probe]))
        {
            if (probe > lineStart && IsIdentPart(source[probe - 1]))
            {
                probe--;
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
            return null;
        }

        // Reject if immediately followed by '(' (skipping optional spaces), which indicates
        // a function/method call or indexed invocation.
        var after = wordEnd;

        while (after < lineEnd && (source[after] == ' ' || source[after] == '\t'))
        {
            after++;
        }

        if (after < lineEnd && source[after] == '(')
        {
            return null;
        }

        // Walk backwards across dotted member segments (e.g. ws.Name or obj.Sub.Value).
        var exprStart = wordStart;
        var segments = 1;

        while (exprStart > lineStart && source[exprStart - 1] == '.')
        {
            var prevEnd = exprStart - 1;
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

        if (!IsSafeExpressionSyntax(expression))
        {
            return null;
        }

        return new Candidate(expression, exprStart, wordEnd);
    }

    /// <summary>
    /// Verifies that an extracted expression and its optional static analyzer hover metadata
    /// represent a safe value-bearing symbol rather than a callable procedure or declaration.
    /// </summary>
    public static bool IsSafeToEvaluate(string expression, string? staticSignature, string[]? staticDetails)
    {
        if (!IsSafeExpressionSyntax(expression))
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

    private static bool IsSafeExpressionSyntax(string expression)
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
            var part = parts[seg];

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

            if (seg > 0 && BlockedMemberNames.Contains(part))
            {
                return false;
            }
        }

        return true;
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
}
