using System.Text;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Preserves the editor's spelling of each identifier and keyword when adopting a line rewrite
/// produced by the native VBE (for example spacing `x=1+2` -> `x = 1 + 2` or closing a string).
/// </summary>
public static partial class AdoptedLineCasing
{
    [GeneratedRegex(@"(?<![&\p{L}\p{M}\p{N}_])[\p{L}_][\p{L}\p{M}\p{N}_]*", RegexOptions.CultureInvariant)]
    private static partial Regex WordPattern();

    /// <summary>
    /// Returns <paramref name="stored"/> with the editor's spelling of each word kept from
    /// <paramref name="written"/>. The VBE also recases an identifier to match the same name
    /// anywhere in the project (`Value` becomes `value` when a parameter somewhere is called that),
    /// while this editor recases to the declaration; taking only spacing and literals avoids a
    /// tug-of-war between the two. When the words differ in count or spelling (`?` became `Print`,
    /// `endif` became `End If`), <paramref name="stored"/> is returned as is. Digits after `&amp;`
    /// belong to a hex/octal literal rather than a word.
    /// </summary>
    public static string WithOurCasing(string written, string stored)
    {
        var word = WordPattern();
        var ours = word.Matches(written);
        var theirs = word.Matches(stored);

        if (ours.Count != theirs.Count)
        {
            return stored;
        }

        for (var at = 0; at < ours.Count; at++)
        {
            if (!string.Equals(ours[at].Value, theirs[at].Value, StringComparison.OrdinalIgnoreCase))
            {
                return stored;
            }
        }

        var shown = new StringBuilder(stored);

        for (var at = theirs.Count - 1; at >= 0; at--)
        {
            shown
                .Remove(theirs[at].Index, theirs[at].Length)
                .Insert(theirs[at].Index, ours[at].Value);
        }

        return shown.ToString();
    }
}
