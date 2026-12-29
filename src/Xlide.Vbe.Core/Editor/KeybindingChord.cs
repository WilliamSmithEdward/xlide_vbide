namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Pure virtual-key chord formatting and custom keybinding matching shared between the host
/// accelerator hook and unit tests (#588).
/// </summary>
public static class KeybindingChord
{
    /// <summary>
    /// Formats a Win32 virtual-key press and modifier state into XLIDE's canonical shortcut notation
    /// (`Ctrl+Shift+Alt+&lt;Key&gt;`), or null when the virtual key is a bare modifier or unsupported.
    /// </summary>
    public static string? Format(uint virtualKey, bool shift, bool control, bool alt)
    {
        var key = KeyName(virtualKey);

        if (key is null)
        {
            return null;
        }

        var parts = new List<string>(4);

        if (control)
        {
            parts.Add("Ctrl");
        }

        if (shift)
        {
            parts.Add("Shift");
        }

        if (alt)
        {
            parts.Add("Alt");
        }

        parts.Add(key);
        return string.Join('+', parts);
    }

    /// <summary>
    /// Canonicalizes a user-configured shortcut string to `Ctrl+Shift+Alt+&lt;Key&gt;` order so
    /// host accelerator matching agrees with `normalizeHotkey` on the editor page.
    /// </summary>
    public static string Normalize(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return string.Empty;
        }

        var trimmed = raw.Trim();
        var parts = new List<string>(4);
        var start = 0;

        for (var i = 0; i < trimmed.Length; i++)
        {
            if (trimmed[i] == '+' && i > start && !string.IsNullOrWhiteSpace(trimmed[start..i]))
            {
                parts.Add(trimmed[start..i].Trim());
                start = i + 1;
            }
        }

        if (start < trimmed.Length)
        {
            var tail = trimmed[start..].Trim();

            if (tail.Length > 0)
            {
                parts.Add(tail);
            }
        }

        var ctrl = false;
        var shift = false;
        var alt = false;
        var key = string.Empty;

        foreach (var part in parts)
        {
            var lower = part.ToLowerInvariant();

            if (lower is "ctrl" or "control" or "cmd" or "ctrlcmd")
            {
                ctrl = true;
            }

            else if (lower == "shift")
            {
                shift = true;
            }

            else if (lower is "alt" or "option")
            {
                alt = true;
            }

            else
            {
                key = NormalizeKeyToken(part, lower);
            }
        }

        if (key.Length == 0)
        {
            return string.Empty;
        }

        var output = new List<string>(4);

        if (ctrl)
        {
            output.Add("Ctrl");
        }

        if (shift)
        {
            output.Add("Shift");
        }

        if (alt)
        {
            output.Add("Alt");
        }

        output.Add(key);
        return string.Join('+', output);
    }

    /// <summary>
    /// Returns true when any non-empty custom binding in <paramref name="keybindings"/> explicitly
    /// claims <paramref name="pressedChord"/>, so the host accelerator hook forwards it to the page
    /// rather than firing a default VBE or surface command (#588).
    /// </summary>
    public static bool IsChordClaimed(string? pressedChord, IReadOnlyDictionary<string, string>? keybindings)
    {
        if (string.IsNullOrWhiteSpace(pressedChord) || keybindings is not { Count: > 0 })
        {
            return false;
        }

        var canonicalPressed = Normalize(pressedChord);

        if (canonicalPressed.Length == 0)
        {
            return false;
        }

        foreach (var pair in keybindings)
        {
            if (string.IsNullOrWhiteSpace(pair.Value))
            {
                continue;
            }

            if (string.Equals(Normalize(pair.Value), canonicalPressed, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private static string NormalizeKeyToken(string token, string lower) => lower switch
    {
        "arrowup" or "up" => "Up",
        "arrowdown" or "down" => "Down",
        "arrowleft" or "left" => "Left",
        "arrowright" or "right" => "Right",
        "escape" or "esc" => "Esc",
        "space" => "Space",
        "enter" or "numpadenter" => "Enter",
        "tab" => "Tab",
        "backspace" => "Backspace",
        "delete" => "Delete",
        "insert" => "Insert",
        "home" => "Home",
        "end" => "End",
        "pageup" => "PageUp",
        "pagedown" => "PageDown",
        "slash" => "/",
        "period" => ".",
        "comma" => ",",
        "semicolon" => ";",
        "quote" => "'",
        "bracketleft" => "[",
        "bracketright" => "]",
        "backslash" => "\\",
        "minus" or "numpadsubtract" => "-",
        "equal" => "=",
        "backquote" => "`",
        "numpadadd" => "+",
        "numpadmultiply" => "*",
        "numpaddivide" => "/",
        _ when token.Length == 1 => char
            .ToUpperInvariant(token[0])
            .ToString(),
        _ when IsFunctionKey(token) => token.ToUpperInvariant(),
        _ => token
    };

    private static bool IsFunctionKey(string token) =>
        token.Length is 2
            or 3
            && (token[0] is 'f' or 'F')
            && int.TryParse(token.AsSpan(1), out var n)
            && n is >= 1
            and <= 24;

    private static string? KeyName(uint virtualKey) => virtualKey switch
    {
        >= 0x41 and <= 0x5A => ((char)virtualKey).ToString(), // A-Z
        >= 0x30 and <= 0x39 => ((char)virtualKey).ToString(), // 0-9
        >= 0x60 and <= 0x69 => ((char)('0' + (virtualKey - 0x60))).ToString(), // Numpad 0-9
        0x6A => "*", // Numpad *
        0x6B => "+", // Numpad +
        0x6D => "-", // Numpad -
        0x6F => "/", // Numpad /
        >= 0x70 and <= 0x87 => $"F{virtualKey - 0x70 + 1}", // F1-F24
        0x08 => "Backspace",
        0x09 => "Tab",
        0x0D => "Enter",
        0x1B => "Esc",
        0x20 => "Space",
        0x21 => "PageUp",
        0x22 => "PageDown",
        0x23 => "End",
        0x24 => "Home",
        0x25 => "Left",
        0x26 => "Up",
        0x27 => "Right",
        0x28 => "Down",
        0x2D => "Insert",
        0x2E => "Delete",
        0xBA => ";",
        0xBB => "=",
        0xBC => ",",
        0xBD => "-",
        0xBE => ".",
        0xBF => "/",
        0xC0 => "`",
        0xDB => "[",
        0xDC => "\\",
        0xDD => "]",
        0xDE => "'",
        _ => null
    };
}
