using System;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// One parsed frame from VBE7's native Call Stack dialog ListBox (#560).
/// </summary>
public sealed record ParsedCallStackFrame(
    int Index,
    string? Project,
    string Module,
    string Procedure,
    int? Line,
    string Raw,
    bool IsNavigable
);

/// <summary>
/// Parses raw entries read from VBE7's native Call Stack ListBox (for example
/// <c>VBAProject.Module1.ProcC</c>, <c>Module1.ProcB</c>, or <c>[&lt;Non-Basic Code&gt;]</c>).
/// </summary>
public static class CallStackFrameParser
{
    private static string StripBidiControls(string value)
    {
        var start = 0;
        var end = value.Length - 1;

        while (start <= end && IsBidiOrWhitespace(value[start]))
        {
            start++;
        }

        while (end >= start && IsBidiOrWhitespace(value[end]))
        {
            end--;
        }

        return start > end ? string.Empty : value[start..(end + 1)];
    }

    private static bool IsBidiOrWhitespace(char c) =>
        char.IsWhiteSpace(c)
            || c is '\u200E'
                or '\u200F'
                or '\u200B'
                or '\uFEFF'
                || (c >= '\u202A' && c <= '\u202E')
                || (c >= '\u2066' && c <= '\u2069');

    private static bool IsBracketedNonBasic(string trimmed) =>
        (trimmed.StartsWith('[') && trimmed.EndsWith(']'))
            || (trimmed.StartsWith('<') && trimmed.EndsWith('>'))
            || (trimmed.StartsWith('\uFF3B') && trimmed.EndsWith('\uFF3D'))
            || (trimmed.StartsWith('\uFF1C') && trimmed.EndsWith('\uFF1E'))
            || (trimmed.StartsWith('\u3010') && trimmed.EndsWith('\u3011'));

    public static ParsedCallStackFrame? Parse(string? raw, int index, int? line = null)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }

        var trimmed = StripBidiControls(raw);

        if (trimmed.Length == 0)
        {
            return null;
        }

        // Non-VBA stack frames appear bracketed in VBE7 (e.g. "[<Non-Basic Code>]" or localized
        // equivalents such as "[<非 Basic コード>]" or RTL/fullwidth variants). Keep them visible in
        // the chain but mark them non-navigable so clicking them does not try to open a module.
        if (IsBracketedNonBasic(trimmed))
        {
            return new ParsedCallStackFrame(index, null, string.Empty, trimmed, null, trimmed, false);
        }

        var parts = trimmed.Split('.', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

        if (parts.Length >= 3)
        {
            var project = parts.Length == 3 ? parts[0] : string.Join('.', parts, 0, parts.Length - 2);
            return new ParsedCallStackFrame(index, project, parts[^2], parts[^1], line, trimmed, true);
        }

        if (parts.Length == 2)
        {
            return new ParsedCallStackFrame(index, null, parts[0], parts[1], line, trimmed, true);
        }

        // A real VBA frame in VBE7 always carries Module.Procedure (or Project.Module.Procedure);
        // bare 1-part or dot-only entries (such as unbracketed runtime labels) are non-navigable.
        var label = parts.Length == 1 ? parts[0] : trimmed;
        return new ParsedCallStackFrame(index, null, string.Empty, label, null, trimmed, false);
    }
}
