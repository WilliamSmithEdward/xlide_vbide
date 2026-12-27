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
    public static ParsedCallStackFrame? Parse(string? raw, int index, int? line = null)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }

        var trimmed = raw.Trim();

        // Non-VBA stack frames appear bracketed in VBE7 (e.g. "[<Non-Basic Code>]" or localized
        // equivalents such as "[<非 Basic コード>]"). Keep them visible in the chain but mark them
        // non-navigable so clicking them does not attempt to open a nonexistent module.
        if ((trimmed.StartsWith('[') && trimmed.EndsWith(']')) || (trimmed.StartsWith('<') && trimmed.EndsWith('>')))
        {
            return new ParsedCallStackFrame(index, null, string.Empty, trimmed, null, trimmed, false);
        }

        var parts = trimmed.Split('.', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

        if (parts.Length >= 3)
        {
            var procedure = parts.Length == 3 ? parts[2] : string.Join('.', parts, 2, parts.Length - 2);
            return new ParsedCallStackFrame(index, parts[0], parts[1], procedure, line, trimmed, true);
        }

        if (parts.Length == 2)
        {
            return new ParsedCallStackFrame(index, null, parts[0], parts[1], line, trimmed, true);
        }

        return new ParsedCallStackFrame(index, null, trimmed, string.Empty, line, trimmed, true);
    }
}
