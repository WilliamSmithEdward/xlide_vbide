using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class KeybindingChordTests
{
    [Theory]
    [InlineData(0x44u, false, true, true, "Ctrl+Alt+D")]
    [InlineData(0x71u, false, true, false, "Ctrl+F2")]
    [InlineData(0x71u, true, false, false, "Shift+F2")]
    [InlineData(0x78u, true, false, false, "Shift+F9")]
    [InlineData(0x7Bu, false, false, false, "F12")]
    [InlineData(0x53u, true, true, false, "Ctrl+Shift+S")]
    [InlineData(0x22u, false, true, false, "Ctrl+PageDown")]
    [InlineData(0x21u, false, true, false, "Ctrl+PageUp")]
    [InlineData(0xBEu, false, true, false, "Ctrl+.")]
    [InlineData(0xBFu, false, false, true, "Alt+/")]
    [InlineData(0x6Bu, false, true, false, "Ctrl++")]
    [InlineData(0x60u, false, true, false, "Ctrl+0")]
    [InlineData(0x30u, false, true, false, "Ctrl+0")]
    [InlineData(0x87u, true, true, true, "Ctrl+Shift+Alt+F24")]
    public void FormatProducesCanonicalShortcuts(
        uint virtualKey,
        bool shift,
        bool control,
        bool alt,
        string expected
    ) => Assert.Equal(expected, KeybindingChord.Format(virtualKey, shift, control, alt));

    [Theory]
    [InlineData(0x10u)] // VK_SHIFT
    [InlineData(0x11u)] // VK_CONTROL
    [InlineData(0x12u)] // VK_MENU
    [InlineData(0x5Bu)] // VK_LWIN
    [InlineData(0x00u)]
    public void FormatReturnsNullForBareModifiersAndUnknownKeys(uint virtualKey) =>
        Assert.Null(KeybindingChord.Format(virtualKey, shift: false, control: true, alt: false));

    [Theory]
    [InlineData("alt+ctrl+d", "Ctrl+Alt+D")]
    [InlineData("shift + ctrl + f8", "Ctrl+Shift+F8")]
    [InlineData("  f12 ", "F12")]
    [InlineData("control+option+arrowup", "Ctrl+Alt+Up")]
    [InlineData("ctrl+period", "Ctrl+.")]
    [InlineData("alt+slash", "Alt+/")]
    [InlineData("ctrl++", "Ctrl++")]
    [InlineData("ctrl + +", "Ctrl++")]
    [InlineData("ctrl+numpadadd", "Ctrl++")]
    [InlineData("ctrl+shift", "")]
    [InlineData("", "")]
    [InlineData("   ", "")]
    [InlineData(null, "")]
    public void NormalizeCanonicalizesModifierOrderAndAliases(string? input, string expected) =>
        Assert.Equal(expected, KeybindingChord.Normalize(input));

    [Fact]
    public void IsChordClaimedMatchesExplicitCustomBindingsRegardlessOfFormatting()
    {
        var keybindings = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["editor.action.revealDefinition"] = "ctrl + f2",
            ["editor.action.quickFix"] = "shift+F9",
            ["save"] = "",
            ["objectBrowser"] = "shift+ctrl+s",
            ["xlide.quickOpen"] = "ctrl+pagedown"
        };

        Assert.True(KeybindingChord.IsChordClaimed("Ctrl+F2", keybindings));
        Assert.True(KeybindingChord.IsChordClaimed("Shift+F9", keybindings));
        Assert.True(KeybindingChord.IsChordClaimed("Ctrl+Shift+S", keybindings));
        Assert.True(KeybindingChord.IsChordClaimed("Ctrl+PageDown", keybindings));

        // Unmodified chords and unbound entries must not be reported as claimed.
        Assert.False(KeybindingChord.IsChordClaimed("F2", keybindings));
        Assert.False(KeybindingChord.IsChordClaimed("F9", keybindings));
        Assert.False(KeybindingChord.IsChordClaimed("Ctrl+S", keybindings));
        Assert.False(KeybindingChord.IsChordClaimed("F5", keybindings));
        Assert.False(KeybindingChord.IsChordClaimed("", keybindings));
        Assert.False(KeybindingChord.IsChordClaimed(null, keybindings));
        Assert.False(KeybindingChord.IsChordClaimed("Ctrl+F2", null));
        Assert.False(KeybindingChord.IsChordClaimed("Ctrl+F2", new Dictionary<string, string>(StringComparer.Ordinal)));
    }
}
