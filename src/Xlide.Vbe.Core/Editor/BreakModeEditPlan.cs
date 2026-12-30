using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Editor;

/// <summary>Whether a break-mode edit can be written via VBE7 Edit-and-Continue or requires Reset.</summary>
public enum BreakModeEditKind
{
    /// <summary>Baseline and updated text are line-for-line identical; nothing to write.</summary>
    NoChange,

    /// <summary>All changed windows are Edit-and-Continue safe and ready for line-level COM writes.</summary>
    Safe,

    /// <summary>At least one change alters declarations, signatures, procedures, or VBE7 reset-only blocks.</summary>
    RequiresReset
}

/// <summary>Result of planning a break-mode write from a native baseline to an edited surface text.</summary>
public readonly record struct BreakModeEditResult(
    BreakModeEditKind Kind,
    IReadOnlyList<LineDiff> Changes,
    string? Reason = null
);

/// <summary>
/// Classifies break-mode edits against VBA/VBE7's empirically measured Edit-and-Continue rules
/// (#607) and maps native stop line numbers across deferred surface edits.
/// </summary>
public static partial class BreakModeEditPlan
{
    private const int MaxMiddleLines = 2048;
    private const int MaxWindows = 64;

    /// <summary>
    /// Plans exact minimal (non-coalesced) line-level break-mode edits between
    /// <paramref name="baseline"/> (native VBE module text) and <paramref name="updated"/>
    /// (XLIDE editor text). Unchanged lines (such as <c>End Sub</c>, <c>Public Sub</c>, or
    /// <c>Dim</c> between two nearby edits) are never swept into a combined delete/insert window.
    /// </summary>
    public static BreakModeEditResult Plan(string baseline, string updated)
    {
        ArgumentNullException.ThrowIfNull(baseline);
        ArgumentNullException.ThrowIfNull(updated);

        var oldLines = SplitLines(baseline);
        var newLines = SplitLines(updated);
        var windows = MinimalWindows(oldLines, newLines, MaxMiddleLines, MaxWindows);

        if (windows is null)
        {
            return new BreakModeEditResult(
                BreakModeEditKind.RequiresReset,
                [],
                "rewrite exceeds break-mode diff window"
            );
        }

        if (windows.Count == 0)
        {
            return new BreakModeEditResult(BreakModeEditKind.NoChange, []);
        }

        var oldScope = ScanModuleStructure(oldLines);
        var newScope = ScanModuleStructure(newLines);

        var shift = 0;

        foreach (var window in windows)
        {
            var oldStart = window.At;
            var oldEnd = window.At + window.Removing - 1;
            var newStart = window.At + shift;
            var newEnd = newStart + window.Inserting - 1;

            // Empirically verified in VBE7 (#607): any COM edit touching or inserting a line
            // continuation (` _`) anywhere in the module prompts VBE7 to reset the project.
            if (oldStart > 1 && EndsWithLineContinuation(oldLines[oldStart - 2]))
            {
                return new BreakModeEditResult(
                    BreakModeEditKind.RequiresReset,
                    [],
                    "line-continued statement modified"
                );
            }

            if (newStart > 1 && newStart - 2 < newLines.Length && EndsWithLineContinuation(newLines[newStart - 2]))
            {
                return new BreakModeEditResult(BreakModeEditKind.RequiresReset, [], "line-continued statement added");
            }

            // Inspect every removed/replaced baseline line.
            for (
                var line = oldStart;
                line <= oldEnd && line <= oldLines.Length;
                line++
            )
            {
                var idx = line - 1;
                var text = oldLines[idx];

                if (EndsWithLineContinuation(text))
                {
                    return new BreakModeEditResult(
                        BreakModeEditKind.RequiresReset,
                        [],
                        "line-continued statement modified"
                    );
                }

                if (oldScope.ProcHeader[idx] || oldScope.ProcEnd[idx])
                {
                    return new BreakModeEditResult(
                        BreakModeEditKind.RequiresReset,
                        [],
                        "procedure header or end modified"
                    );
                }

                if (!oldScope.InsideProcedure[idx])
                {
                    if (!IsBlankOrComment(text))
                    {
                        return new BreakModeEditResult(
                            BreakModeEditKind.RequiresReset,
                            [],
                            "declarations section modified"
                        );
                    }

                    continue;
                }

                if (IsExistingLocalDeclaration(text))
                {
                    return new BreakModeEditResult(
                        BreakModeEditKind.RequiresReset,
                        [],
                        "existing local declaration modified or deleted"
                    );
                }

                if (IsVbeResetOnlyBlockStatement(text))
                {
                    return new BreakModeEditResult(
                        BreakModeEditKind.RequiresReset,
                        [],
                        "With or Select Case statement modified"
                    );
                }
            }

            // Inspect every inserted/replacement updated line.
            for (
                var line = newStart;
                line <= newEnd && line <= newLines.Length;
                line++
            )
            {
                var idx = line - 1;
                var text = newLines[idx];

                if (EndsWithLineContinuation(text))
                {
                    return new BreakModeEditResult(
                        BreakModeEditKind.RequiresReset,
                        [],
                        "line-continued statement added"
                    );
                }

                if (newScope.ProcHeader[idx] || newScope.ProcEnd[idx])
                {
                    return new BreakModeEditResult(
                        BreakModeEditKind.RequiresReset,
                        [],
                        "procedure header or end added"
                    );
                }

                if (!newScope.InsideProcedure[idx])
                {
                    if (!IsBlankOrComment(text))
                    {
                        return new BreakModeEditResult(
                            BreakModeEditKind.RequiresReset,
                            [],
                            "declarations section edit added"
                        );
                    }

                    continue;
                }

                if (IsVbeResetOnlyBlockStatement(text))
                {
                    return new BreakModeEditResult(
                        BreakModeEditKind.RequiresReset,
                        [],
                        "With or Select Case statement added"
                    );
                }
            }

            shift += window.Inserting - window.Removing;
        }

        return new BreakModeEditResult(BreakModeEditKind.Safe, windows);
    }

    /// <summary>
    /// Maps a human-readable planner or runtime refusal reason to a canonical localization key
    /// suffix so the workbench can explain why an edit requires resetting VBA (#607).
    /// </summary>
    public static string ReasonCode(string? reason) => reason switch
    {
        "procedureSignatureOrStructure" or "procedure header or end modified" or "procedure header or end added" =>
            "procedureSignatureOrStructure",
        "declarationsChanged" or "declarations section modified" or "declarations section edit added" =>
            "declarationsChanged",
        "existingLocalDeclaration" or "existing local declaration modified or deleted" => "existingLocalDeclaration",
        "lineContinuation" or "line-continued statement modified" or "line-continued statement added" =>
            "lineContinuation",
        "blockStructure" or "With or Select Case statement modified" or "With or Select Case statement added" =>
            "blockStructure",
        "activeCallSite" => "activeCallSite",
        "largeRewrite" or "rewrite exceeds break-mode diff window" => "largeRewrite",
        _ => "general"
    };

    /// <summary>
    /// Maps a 1-based line number in <paramref name="baseline"/> to its shifted 1-based line number
    /// in <paramref name="updated"/> so the yellow current-statement marker tracks line insertions
    /// and deletions above the stop while writeback is deferred in Break Mode (#607).
    /// When <paramref name="preferExecutable"/> is true and <paramref name="baselineLine"/> falls
    /// inside a modified or deleted window whose mapped line is non-executable (such as a commented
    /// <c>'Stop</c>, blank line, or <c>Dim</c>), advances forward within the same procedure to the
    /// next executable statement just as native VBE7 does.
    /// </summary>
    public static int MapLine(string baseline, string updated, int baselineLine, bool preferExecutable = true)
    {
        ArgumentNullException.ThrowIfNull(baseline);
        ArgumentNullException.ThrowIfNull(updated);

        if (baselineLine < 1)
        {
            return 1;
        }

        var updatedTotal = Math.Max(1, LineDiff.CountLines(updated));

        if (string.Equals(baseline, updated, StringComparison.Ordinal))
        {
            return Math.Min(baselineLine, updatedTotal);
        }

        var oldLines = SplitLines(baseline);
        var newLines = SplitLines(updated);
        var windows = MinimalWindows(oldLines, newLines, MaxMiddleLines, maxWindows: 256);

        if (windows is null)
        {
            return Math.Clamp(baselineLine, 1, updatedTotal);
        }

        var shift = 0;

        foreach (var window in windows)
        {
            var oldStart = window.At;
            var oldEndExclusive = window.At + window.Removing;

            if (oldEndExclusive <= baselineLine)
            {
                shift += window.Inserting - window.Removing;
                continue;
            }

            if (oldStart > baselineLine)
            {
                break;
            }

            // baselineLine falls inside a replaced/deleted window; keep the marker anchored
            // proportionally inside the replacement window (or at its start if deleted), and
            // when mapping the debugger stop line, advance forward within the same procedure
            // past comments, blank lines, or declarations onto the next executable statement (#607).
            var offsetInWindow = baselineLine - oldStart;
            var mappedInWindow = window.Inserting > 0 ? Math.Min(offsetInWindow, window.Inserting - 1) : 0;
            var candidateIdx = oldStart + shift - 1 + mappedInWindow;

            if (
                preferExecutable
                && candidateIdx >= 0
                && candidateIdx < newLines.Length
                && !IsExecutableStopTarget(newLines[candidateIdx])
            )
            {
                for (var scanIdx = candidateIdx + 1; scanIdx < newLines.Length; scanIdx++)
                {
                    if (IsProcedureHeader(newLines[scanIdx]))
                    {
                        break;
                    }

                    if (IsExecutableStopTarget(newLines[scanIdx]))
                    {
                        return Math.Clamp(scanIdx + 1, 1, updatedTotal);
                    }
                }
            }

            return Math.Clamp(oldStart + shift + mappedInWindow, 1, updatedTotal);
        }

        return Math.Clamp(baselineLine + shift, 1, updatedTotal);
    }

    private readonly record struct ModuleStructure(bool[] InsideProcedure, bool[] ProcHeader, bool[] ProcEnd);

    /// <summary>
    /// Computes exact minimal (non-coalesced) <see cref="LineDiff"/> windows via Myers O(ND)
    /// shortest edit script over the prefix/suffix-trimmed middle span. Returns null when the
    /// diff exceeds <paramref name="maxMiddleLines"/> or <paramref name="maxWindows"/>.
    /// </summary>
    private static List<LineDiff>? MinimalWindows(
        string[] oldLines,
        string[] newLines,
        int maxMiddleLines,
        int maxWindows
    )
    {
        var oldTotal = oldLines.Length;
        var newTotal = newLines.Length;

        var prefix = 0;

        while (prefix < oldTotal && prefix < newTotal && LinesEqualForBreakWrite(oldLines[prefix], newLines[prefix]))
        {
            prefix++;
        }

        if (prefix == oldTotal && prefix == newTotal)
        {
            return [];
        }

        var suffix = 0;

        while (
            prefix + suffix < oldTotal
            && prefix + suffix < newTotal
            && LinesEqualForBreakWrite(oldLines[oldTotal - 1 - suffix], newLines[newTotal - 1 - suffix])
        )
        {
            suffix++;
        }

        var n = oldTotal - prefix - suffix;
        var m = newTotal - prefix - suffix;

        if (n == 0 || m == 0)
        {
            return [BuildWindow(oldLines, newLines, prefix, n, prefix, m, newTotal)];
        }

        if (n > maxMiddleLines || m > maxMiddleLines)
        {
            return null;
        }

        var maxD = Math.Min(n + m, maxMiddleLines);
        var offset = maxD;
        var v = new int[(2 * maxD) + 1];
        var trace = new List<int[]>();
        var foundD = -1;

        for (var d = 0; d <= maxD; d++)
        {
            var snapshot = new int[(2 * d) + 1];

            for (var k = -d; k <= d; k += 2)
            {
                int x;

                if (k == -d || (k != d && v[offset + k - 1] < v[offset + k + 1]))
                {
                    x = v[offset + k + 1];
                }

                else
                {
                    x = v[offset + k - 1] + 1;
                }

                var y = x - k;

                while (x < n && y < m && LinesEqualForBreakWrite(oldLines[prefix + x], newLines[prefix + y]))
                {
                    x++;
                    y++;
                }

                v[offset + k] = x;
                snapshot[k + d] = x;

                if (x >= n && y >= m)
                {
                    foundD = d;
                    break;
                }
            }

            trace.Add(snapshot);

            if (foundD >= 0)
            {
                break;
            }
        }

        if (foundD < 0)
        {
            return null;
        }

        var ops = new List<sbyte>(n + m);
        var cx = n;
        var cy = m;

        for (var d = foundD; d > 0; d--)
        {
            var prev = trace[d - 1];
            var prevD = d - 1;
            var k = cx - cy;

            int prevK;

            if (k == -d || (k != d && prev[k - 1 + prevD] < prev[k + 1 + prevD]))
            {
                prevK = k + 1;
            }

            else
            {
                prevK = k - 1;
            }

            var prevX = prev[prevK + prevD];
            var prevY = prevX - prevK;

            while (cx > prevX && cy > prevY)
            {
                ops.Add(0);
                cx--;
                cy--;
            }

            if (cx == prevX)
            {
                ops.Add(1);
                cy--;
            }

            else
            {
                ops.Add(-1);
                cx--;
            }
        }

        while (cx > 0 && cy > 0)
        {
            ops.Add(0);
            cx--;
            cy--;
        }

        ops.Reverse();

        var windows = new List<LineDiff>();
        var oi = prefix;
        var ni = prefix;
        var idx = 0;

        while (idx < ops.Count)
        {
            if (ops[idx] == 0)
            {
                oi++;
                ni++;
                idx++;
                continue;
            }

            var startO = oi;
            var startN = ni;
            var del = 0;
            var ins = 0;

            while (idx < ops.Count && ops[idx] != 0)
            {
                if (ops[idx] < 0)
                {
                    del++;
                    oi++;
                }

                else
                {
                    ins++;
                    ni++;
                }

                idx++;
            }

            if (windows.Count >= maxWindows)
            {
                return null;
            }

            windows.Add(BuildWindow(oldLines, newLines, startO, del, startN, ins, newTotal));
        }

        return windows;
    }

    /// <summary>
    /// Returns true when two lines are identical to VBE7's CodeModule compiler: exact length and
    /// exact characters inside string literals and comments, allowing only keyword/identifier
    /// casing differences in code tokens (since VBE7 enforces its own keyword and project-wide
    /// symbol-table casing on every write and prompts Reset if <c>ReplaceLine</c> touches a
    /// declaration line solely for casing, #607).
    /// </summary>
    private static bool LinesEqualForBreakWrite(string a, string b)
    {
        if (string.Equals(a, b, StringComparison.Ordinal))
        {
            return true;
        }

        if (a.Length != b.Length)
        {
            return false;
        }

        var inString = false;

        for (var i = 0; i < a.Length; i++)
        {
            var ca = a[i];
            var cb = b[i];

            if (inString)
            {
                if (ca != cb)
                {
                    return false;
                }

                if (ca == '"')
                {
                    if (i + 1 < a.Length && a[i + 1] == '"' && b[i + 1] == '"')
                    {
                        i++;
                        continue;
                    }

                    inString = false;
                }

                continue;
            }

            if (ca == '"' || cb == '"')
            {
                if (ca != cb)
                {
                    return false;
                }

                inString = true;
                continue;
            }

            if (ca == '\'' || cb == '\'')
            {
                return a
                    .AsSpan(i)
                    .SequenceEqual(b.AsSpan(i));
            }

            if (IsRemCommentAt(a, i) && IsRemCommentAt(b, i))
            {
                return a
                    .AsSpan(i + 3)
                    .SequenceEqual(b.AsSpan(i + 3));
            }

            if (ca != cb && char.ToUpperInvariant(ca) != char.ToUpperInvariant(cb))
            {
                return false;
            }
        }

        return true;
    }

    private static bool IsRemCommentAt(string line, int i) =>
        i + 3 <= line.Length
            && (line[i] == 'R' || line[i] == 'r')
            && (line[i + 1] == 'e' || line[i + 1] == 'E')
            && (line[i + 2] == 'm' || line[i + 2] == 'M')
            && (i == 0
                || line[i - 1] == ' '
                || line[i - 1] == '\t'
                || (line[i - 1] == ':' && !(i + 1 < line.Length && line[i] == '=')))
            && (i + 3 == line.Length || line[i + 3] == ' ' || line[i + 3] == '\t');

    private static LineDiff BuildWindow(
        string[] oldLines,
        string[] newLines,
        int oldStartZeroBased,
        int removing,
        int newStartZeroBased,
        int inserting,
        int newTotal
    )
    {
        var text = inserting > 0 ? string.Join("\r\n", newLines, newStartZeroBased, inserting) : string.Empty;
        var removed = removing > 0 ? string.Join("\r\n", oldLines, oldStartZeroBased, removing) : string.Empty;

        return new LineDiff(LineChange.Window, oldStartZeroBased + 1, removing, inserting, text, removed, newTotal);
    }

    private static ModuleStructure ScanModuleStructure(string[] lines)
    {
        var count = lines.Length;
        var inside = new bool[count];
        var header = new bool[count];
        var end = new bool[count];

        var inProcedure = false;
        var inHeaderContinuation = false;

        for (var i = 0; i < count; i++)
        {
            var line = lines[i];

            if (inHeaderContinuation)
            {
                header[i] = true;
                inHeaderContinuation = EndsWithLineContinuation(line);

                if (!inHeaderContinuation && ContainsInlineProcEnd(line))
                {
                    end[i] = true;
                    inProcedure = false;
                }

                continue;
            }

            if (!inProcedure)
            {
                if (IsProcedureHeader(line))
                {
                    header[i] = true;
                    inProcedure = true;
                    inHeaderContinuation = EndsWithLineContinuation(line);

                    if (!inHeaderContinuation && ContainsInlineProcEnd(line))
                    {
                        end[i] = true;
                        inProcedure = false;
                    }
                }

                continue;
            }

            if (IsProcedureEnd(line))
            {
                end[i] = true;
                inProcedure = false;
                continue;
            }

            inside[i] = true;
        }

        return new ModuleStructure(inside, header, end);
    }

    private static string[] SplitLines(string text) =>
        text.Length == 0
            ? []
            : text
                .Replace("\r\n", "\n")
                .Replace('\r', '\n')
                .Split('\n');

    private static bool IsBlankOrComment(string line)
    {
        var trimmed = line.TrimStart();
        return trimmed.Length == 0 || trimmed[0] == '\'' || RemCommentRegex().IsMatch(trimmed);
    }

    private static bool IsProcedureHeader(string line) => AnySubStatementMatches(line, ProcHeaderRegex());

    private static bool IsProcedureEnd(string line) => AnySubStatementMatches(line, ProcEndRegex());

    private static bool ContainsInlineProcEnd(string line)
    {
        var code = StripStringsAndComments(line);
        return InlineProcEndRegex().IsMatch(code);
    }

    private static bool IsExistingLocalDeclaration(string line) =>
        AnySubStatementMatches(line, LocalDeclarationRegex());

    /// <summary>
    /// Returns true when the 1-based line in <paramref name="source"/> is an executable statement
    /// that can carry VBE7's current-statement pointer (not blank, comment, procedure header, or
    /// pure <c>Dim</c>/<c>Static</c>/<c>Const</c> declaration, #607).
    /// </summary>
    public static bool IsExecutableLine(string source, int oneBasedLine)
    {
        ArgumentNullException.ThrowIfNull(source);

        if (oneBasedLine < 1)
        {
            return false;
        }

        var lines = SplitLines(source);
        return oneBasedLine <= lines.Length && IsExecutableStopTarget(lines[oneBasedLine - 1]);
    }

    private static bool IsExecutableStopTarget(string line)
    {
        if (IsBlankOrComment(line) || IsProcedureHeader(line))
        {
            return false;
        }

        var code = StripStringsAndComments(line).Trim();

        if (code.Length == 0 || code[0] == '#')
        {
            return false;
        }

        foreach (var rawPart in SplitStatementColons(code))
        {
            var part = StripAllLeadingLabels(rawPart.Trim());

            if (part.Length == 0)
            {
                continue;
            }

            if (!LocalDeclarationRegex().IsMatch(part))
            {
                return true;
            }
        }

        return false;
    }

    private static string StripAllLeadingLabels(string segment)
    {
        var cur = segment;

        while (cur.Length > 0)
        {
            var match = LineLabelRegex().Match(cur);

            if (!match.Success)
            {
                break;
            }

            if (match.Groups["lbl"].Success && NonLabelKeywords.Contains(match.Groups["lbl"].Value))
            {
                break;
            }

            cur = cur[match.Length..].TrimStart();
        }

        return cur;
    }

    private static bool IsVbeResetOnlyBlockStatement(string line) =>
        AnySubStatementMatches(line, ResetOnlyBlockRegex());

    private static bool EndsWithLineContinuation(string line)
    {
        // Empirically verified in VBE7 (#607): VBA joins physical line continuations (` _`)
        // BEFORE stripping `'` or `Rem` comments, so even `' comment _` continues the comment
        // onto the next physical line and prompts VBE7 to reset in Break Mode. Closed string
        // literals (`"text _"`) end in `"` rather than `_`, so trimming trailing whitespace on
        // the physical line matches VBE7's continuation scanner.
        var trimmed = line.TrimEnd();
        return trimmed.Length >= 2 && trimmed[^1] == '_' && char.IsWhiteSpace(trimmed[^2]);
    }

    private static bool AnySubStatementMatches(string line, Regex pattern)
    {
        var code = StripStringsAndComments(line).Trim();

        if (code.Length == 0)
        {
            return false;
        }

        // Preprocessor directives (`#If`, `#Else`, `#End If`, `#Const`) apply to the whole line.
        if (code[0] == '#')
        {
            return pattern.IsMatch(code);
        }

        return AnySegmentMatches(code, pattern);
    }

    private static bool AnySegmentMatches(string segmentText, Regex pattern)
    {
        foreach (var rawPart in SplitStatementColons(segmentText))
        {
            var part = StripLeadingLabels(rawPart.Trim());

            if (part.Length == 0)
            {
                continue;
            }

            if (pattern.IsMatch(part))
            {
                return true;
            }

            // Single-line `If cond Then <stmt> [Else <stmt2>]` or `Else <stmt>` can embed
            // declarations, block openers, or colon-separated sub-statements on either branch.
            foreach (var branch in UnwrapInlineBranches(part))
            {
                if (AnySegmentMatches(branch, pattern))
                {
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>
    /// Splits a stripped VBA code line on statement-separator colons (<c>:</c>) while keeping
    /// named-argument operators (<c>:=</c>) intact inside their call expressions.
    /// </summary>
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

            // `:=` is VBA's named-argument assignment operator, never a statement separator.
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

    private static string StripLeadingLabels(string segment)
    {
        var cur = segment;

        while (cur.Length > 0)
        {
            var m = LeadingNumericLabelRegex().Match(cur);

            if (!m.Success)
            {
                break;
            }

            cur = cur[m.Length..].TrimStart();
        }

        return cur;
    }

    private static IEnumerable<string> UnwrapInlineBranches(string segment)
    {
        var elsePrefixMatch = InlineElsePrefixRegex().Match(segment);

        if (elsePrefixMatch.Success)
        {
            var rest = segment[elsePrefixMatch.Length..].TrimStart();

            if (rest.Length > 0)
            {
                yield return rest;
            }

            yield break;
        }

        var thenMatch = InlineThenSplitRegex().Match(segment);

        if (thenMatch.Success)
        {
            var afterThen = thenMatch.Groups["after"].Value.TrimStart();

            if (afterThen.Length == 0)
            {
                yield break;
            }

            var trailingElse = TrailingInlineElseSplitRegex().Match(afterThen);

            if (trailingElse.Success)
            {
                var thenBranch = trailingElse.Groups["thenPart"].Value.Trim();
                var elseBranch = trailingElse.Groups["elsePart"].Value.Trim();

                if (thenBranch.Length > 0)
                {
                    yield return thenBranch;
                }

                if (elseBranch.Length > 0)
                {
                    yield return elseBranch;
                }
            }

            else
            {
                yield return afterThen;
            }

            yield break;
        }

        // Handle `<stmt1> Else <stmt2>` when an earlier colon inside `Then <stmt0>: <stmt1> Else <stmt2>`
        // left `Else <stmt2>` attached to `<stmt1>`.
        var midElse = TrailingInlineElseSplitRegex().Match(segment);

        if (midElse.Success)
        {
            var left = midElse.Groups["thenPart"].Value.Trim();
            var right = midElse.Groups["elsePart"].Value.Trim();

            if (left.Length > 0 && !string.Equals(left, segment, StringComparison.Ordinal))
            {
                yield return left;
            }

            if (right.Length > 0)
            {
                yield return right;
            }
        }
    }

    private static string StripStringsAndComments(string line)
    {
        if (line.Length == 0)
        {
            return string.Empty;
        }

        var inString = false;
        var buffer = line.Length <= 512 ? stackalloc char[line.Length] : new char[line.Length];
        var written = 0;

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

                buffer[written++] = ' ';
                continue;
            }

            if (ch == '"')
            {
                inString = true;
                buffer[written++] = ' ';
                continue;
            }

            if (ch == '\'')
            {
                break;
            }

            // In VBA, `Rem` at the start of a sub-statement (beginning of line or after `:`,
            // excluding `:=`) comments out the entire remainder of the physical line, including
            // any colons or trailing `_` inside the comment.
            if (ch == ':' && !(i + 1 < line.Length && line[i + 1] == '='))
            {
                var probe = i + 1;

                while (probe < line.Length && char.IsWhiteSpace(line[probe]))
                {
                    probe++;
                }

                if (StartsWithRemComment(line.AsSpan(probe)))
                {
                    break;
                }
            }

            buffer[written++] = ch;
        }

        var result = new string(buffer[..written]);
        return RemCommentRegex().IsMatch(result.TrimStart()) ? string.Empty : result;
    }

    private static bool StartsWithRemComment(ReadOnlySpan<char> span) =>
        span.Length >= 3
            && span[..3].Equals("Rem", StringComparison.OrdinalIgnoreCase)
            && (span.Length == 3 || char.IsWhiteSpace(span[3]));

    [GeneratedRegex(@"^Rem(?:\s|$)", RegexOptions.IgnoreCase)]
    private static partial Regex RemCommentRegex();

    [GeneratedRegex(
        @"^(?:(?:Public|Private|Friend|Global)\s+)?(?:Static\s+)?(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+[\p{L}_][\p{L}\p{N}\p{M}_]*\b",
        RegexOptions.IgnoreCase
    )]
    private static partial Regex ProcHeaderRegex();

    [GeneratedRegex(
        @"^(?:(?:\d+|[\p{L}_][\p{L}\p{N}\p{M}_]*:(?!=))\s*)?End\s+(?:Sub|Function|Property)\b",
        RegexOptions.IgnoreCase
    )]
    private static partial Regex ProcEndRegex();

    [GeneratedRegex(
        @":(?!=)\s*(?:(?:\d+|[\p{L}_][\p{L}\p{N}\p{M}_]*:(?!=))\s*)?End\s+(?:Sub|Function|Property)\b",
        RegexOptions.IgnoreCase
    )]
    private static partial Regex InlineProcEndRegex();

    [GeneratedRegex(
        @"^(?:#|Attribute\b|Option\b|Def(?:Bool|Byte|Int|Lng|LngLng|LngPtr|Cur|Sng|Dbl|Dec|Date|Str|Obj|Var)\b|Dim\b|Static\b|Const\b|Declare\b|Type\b|End\s+Type\b|Enum\b|End\s+Enum\b|Event\b|Implements\b)",
        RegexOptions.IgnoreCase
    )]
    private static partial Regex LocalDeclarationRegex();

    [GeneratedRegex(
        @"^(?:#|With\b|End\s+With\b|Select\s+Case\b|Case\b|End\s+Select\b|Attribute\b|Option\b|Def(?:Bool|Byte|Int|Lng|LngLng|LngPtr|Cur|Sng|Dbl|Dec|Date|Str|Obj|Var)\b|End\s+(?:Type|Enum)\b)",
        RegexOptions.IgnoreCase
    )]
    private static partial Regex ResetOnlyBlockRegex();

    [GeneratedRegex(@"^(?:(?<num>\d+)(?:\s|$)|(?<lbl>[\p{L}_][\p{L}\p{N}\p{M}_]*):(?!=))", RegexOptions.IgnoreCase)]
    private static partial Regex LineLabelRegex();

    [GeneratedRegex(@"^\d+\s+")]
    private static partial Regex LeadingNumericLabelRegex();

    [GeneratedRegex(@"^Else\s+", RegexOptions.IgnoreCase)]
    private static partial Regex InlineElsePrefixRegex();

    [GeneratedRegex(@"^(?:ElseIf|If)\b.+?\bThen\s+(?<after>.+)$", RegexOptions.IgnoreCase)]
    private static partial Regex InlineThenSplitRegex();

    [GeneratedRegex(@"^(?<thenPart>.+?)\s+Else\s+(?<elsePart>.+)$", RegexOptions.IgnoreCase)]
    private static partial Regex TrailingInlineElseSplitRegex();

    private static readonly HashSet<string> NonLabelKeywords = new(StringComparer.OrdinalIgnoreCase)
    {
        "Else", "Do", "Loop", "Wend", "Next", "Stop", "End", "Return", "Resume", "Exit"
    };

    /// <summary>
    /// True when <paramref name="removed"/> and <paramref name="inserted"/> share any VBA line
    /// label or line number. Insert-after-then-delete cannot be used on such a window because
    /// transiently holding both copies in the same procedure produces a duplicate-label error.
    /// </summary>
    public static bool HasSharedLineLabel(string removed, string inserted)
    {
        if (string.IsNullOrEmpty(removed) || string.IsNullOrEmpty(inserted))
        {
            return false;
        }

        HashSet<string>? removedLabels = null;

        foreach (var line in SplitLines(removed))
        {
            if (ExtractLineLabel(line) is { } label)
            {
                removedLabels ??= new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                removedLabels.Add(label);
            }
        }

        if (removedLabels is null)
        {
            return false;
        }

        foreach (var line in SplitLines(inserted))
        {
            if (ExtractLineLabel(line) is { } label && removedLabels.Contains(label))
            {
                return true;
            }
        }

        return false;
    }

    private static string? ExtractLineLabel(string line)
    {
        var code = StripStringsAndComments(line).TrimStart();

        if (code.Length == 0)
        {
            return null;
        }

        var match = LineLabelRegex().Match(code);

        if (!match.Success)
        {
            return null;
        }

        if (match.Groups["num"].Success)
        {
            return match.Groups["num"].Value;
        }

        var label = match.Groups["lbl"].Value;
        return NonLabelKeywords.Contains(label) ? null : label;
    }
}
