namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Reads what a code pane's window caption can tell us, and is explicit about what it cannot.
///
/// The editor gives code panes and the Immediate window the same window class, so the caption is
/// the only thing that separates them by inspection. It is also localised, so it is treated as a
/// hint that narrows candidates and never as proof. The object model's pane collection remains the
/// authority for which components actually have panes open; this only helps match a window to one
/// of them.
/// </summary>
public static class CodePaneCaption
{
    /// <summary>
    /// The suffix an English editor appends to a code pane's caption. Other languages use their own,
    /// which is exactly why a failed match here means "unknown", not "not a code pane".
    /// </summary>
    private const string EnglishSuffix = " (Code)";

    /// <summary>
    /// Extracts the component name a caption appears to name, or null when the caption does not
    /// have the shape of a code pane caption in a language we recognise.
    /// </summary>
    public static string? ComponentName(string? caption)
    {
        if (string.IsNullOrWhiteSpace(caption))
        {
            return null;
        }

        var trimmed = caption.Trim();

        if (!trimmed.EndsWith(EnglishSuffix, StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var name = trimmed[..^EnglishSuffix.Length].Trim();
        return name.Length == 0 ? null : name;
    }

    /// <summary>
    /// True when the caption is one the editor uses for a window that is not a code pane, even
    /// though it carries the same window class. Only the cases we can recognise are listed; an
    /// unrecognised caption is not evidence either way.
    /// </summary>
    public static bool IsKnownNonCodePane(string? caption)
    {
        if (string.IsNullOrWhiteSpace(caption))
        {
            return false;
        }

        var trimmed = caption.Trim();
        return trimmed.Equals("Immediate", StringComparison.OrdinalIgnoreCase)
            || trimmed.Equals("Locals", StringComparison.OrdinalIgnoreCase)
            || trimmed.Equals("Watches", StringComparison.OrdinalIgnoreCase)
            || trimmed.Equals("Object Browser", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Extracts the prefix before the trailing parenthesized code-pane suffix (such as
    /// <c>(Code)</c>, <c>(Code-Fenster)</c>, or a localized equivalent), or null when the caption
    /// does not end with a parenthesized suffix.
    /// </summary>
    private static string? StripParenthesizedSuffix(string trimmed)
    {
        var fromEnglish = ComponentName(trimmed);

        if (fromEnglish is not null)
        {
            return fromEnglish;
        }

        if (!trimmed.EndsWith(')'))
        {
            return null;
        }

        var open = trimmed.LastIndexOf('(');

        if (open <= 0 || trimmed.Length - open < 3)
        {
            return null;
        }

        var head = trimmed[..open].TrimEnd();
        return head.Length == 0 ? null : head;
    }

    /// <summary>
    /// Extracts the optional project prefix from a host-qualified code-pane caption such as
    /// Access's <c>MyDatabase - Form_Main (Code)</c> when matched to <paramref name="component"/>,
    /// or null when the caption names only the component.
    /// </summary>
    public static string? ProjectPrefix(string? caption, string component)
    {
        if (string.IsNullOrWhiteSpace(caption) || string.IsNullOrWhiteSpace(component))
        {
            return null;
        }

        var head = StripParenthesizedSuffix(caption.Trim());

        if (head is null || string.Equals(head, component, StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        const string separator = " - ";
        var suffix = separator + component;

        if (head.Length <= suffix.Length || !head.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var prefix = head[..^suffix.Length].Trim();
        return prefix.Length == 0 ? null : prefix;
    }

    /// <summary>
    /// Chooses which of the components known to have a pane open corresponds to a caption.
    ///
    /// Matching on the name the caption carries is what makes this work in a localised editor: the
    /// suffix may be unrecognisable while the component name, which the user chose, is not.
    /// Microsoft Access (and multi-project hosts) qualify code-pane captions with the project name
    /// separated by <c>" - "</c> (for example <c>SalesDb - Form_Orders (Code)</c>), so when no
    /// open component matches the full head, the segment after the last <c>" - "</c> is checked
    /// as an exact component match.
    /// </summary>
    public static string? MatchComponent(string? caption, IReadOnlyCollection<string> openComponents)
    {
        ArgumentNullException.ThrowIfNull(openComponents);

        if (string.IsNullOrWhiteSpace(caption) || openComponents.Count == 0 || IsKnownNonCodePane(caption))
        {
            return null;
        }

        var trimmed = caption.Trim();
        var head = StripParenthesizedSuffix(trimmed);

        if (head is null)
        {
            return null;
        }

        foreach (var component in openComponents)
        {
            if (string.Equals(component, head, StringComparison.OrdinalIgnoreCase))
            {
                return component;
            }
        }

        // Host-qualified code-pane caption: "<Project> - <Component> (Code)" or localised
        // "<Project> - <Component> (<Suffix>)". VBA component names cannot contain spaces or
        // hyphens, so the segment after the last " - " is unambiguous even when the database or
        // project name itself contains " - ".
        var separatorIndex = head.LastIndexOf(" - ", StringComparison.Ordinal);

        if (separatorIndex > 0)
        {
            var qualifiedName = head[(separatorIndex + 3)..].Trim();

            if (qualifiedName.Length > 0)
            {
                foreach (var component in openComponents)
                {
                    if (string.Equals(component, qualifiedName, StringComparison.OrdinalIgnoreCase))
                    {
                        return component;
                    }
                }
            }
        }

        return null;
    }
}
