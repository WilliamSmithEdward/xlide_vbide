using System.Globalization;
using System.Text;

namespace Xlide.Vbe.Core.Forms;

/// <summary>
/// The form markup: a UserForm's design as text, in a dialect of xlide's own.
///
/// This is a PROJECTION, never a source of truth. The MSForms designer model keeps writing
/// `.frm` and `.frx`; the markup is generated from a walk of that model and applied back to it
/// as a name-keyed diff, so a developer without xlide sees a perfectly ordinary form and a
/// developer with it gets a text surface - diffable, undoable, searchable - over the same
/// design (docs/userform-designer.md, the markup layer).
///
/// THE DIALECT IS XAML-SHAPED, 2026-08-17 (the owner: "xaml is likely the better analog to
/// replicate"). A control is an ELEMENT, everything it has is an ATTRIBUTE, and everything it
/// contains is a child element:
///
///     &lt;Form Name="EntryForm" Caption="Quarter Entry" Width="360" Height="320"&gt;
///         &lt;Frame Name="Options" Caption="Freight" Left="12" Top="112" SpecialEffect="2"&gt;
///             &lt;OptionButton Name="PickGround" Caption="Ground" Left="8" Top="14" /&gt;
///         &lt;/Frame&gt;
///     &lt;/Form&gt;
///
/// It replaced an indented line dialect whose containers put their own properties and their
/// children at the SAME depth, with only the `=` to tell them apart - which stopped being
/// tolerable once the saved baseline started giving every control property lines of its own.
///
/// EVERY VALUE IS QUOTED and the document carries no type information at all: `Left="12"` and
/// `Caption="12"` are spelled alike on purpose. The parser guesses a kind from the content for
/// the canvas and the printer, and the APPLY does not rely on that guess - it asks the property
/// itself what it is. Colours keep VBA's flavour, `#rrggbb` for a literal and a name like
/// `ButtonFace` for a system colour, so the theme question survives a round trip. Comments are
/// `&lt;!-- --&gt;`. Indentation is presentation now, not structure.
///
/// Everything here is text in, records out, and back - no COM, no host - which is what makes
/// the language testable without Excel and shared verbatim between the generate and apply
/// sides. The control list is flat with parent NAMES rather than nested records, because that
/// is the shape the designer walk answers and the shape the diff wants.
/// </summary>
public static class FormMarkup
{
    // FOUR, the owner's call (2026-08-13): two-space levels read too shallow in a document
    // whose whole structure is its indentation. The parser refuses other multiples, so the
    // printer and every hand-written document agree about what a level is.
    private const int IndentWidth = 4;

    /// <summary>
    /// The kinds a MultiPage's children must be, and the kinds that may hold children at all.
    /// Case-insensitive membership, because the dialect is VBA's.
    /// </summary>
    private static readonly HashSet<string> Containers =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "Frame",
        "MultiPage",
        "Page",
        "TabStrip"
    ];

    // ------------------------------------------------------------------ printing

    /// <summary>
    /// The canonical text of a form. Deterministic - model order, fixed formatting - so a
    /// regeneration diffs cleanly against the last one.
    /// </summary>
    public static string Print(FormSpec form)
    {
        ArgumentNullException.ThrowIfNull(form);

        var text = new StringBuilder();
        text
            .Append("<Form Name=\"")
            .Append(form.Name)
            .Append('"');

        if (form.Caption is not null)
        {
            text
                .Append(" Caption=")
                .Append(Quoted(form.Caption));
        }

        if (form.Width is { } width && form.Height is { } height)
        {
            text
                .Append(" Width=")
                .Append(Quoted(Number(width)))
                .Append(" Height=")
                .Append(Quoted(Number(height)));
        }

        foreach (var property in form.Properties)
        {
            AppendAttribute(text, property);
        }

        text.AppendLine(">");

        // Children under their container by index rather than flat name, so duplicate names
        // (including nested duplicates or sibling MultiPages each containing Page1) cannot cause
        // duplicate output or infinite recursion.
        var childrenByIndex = new Dictionary<int, List<int>>();
        var roots = new List<int>();
        var firstIndexByName = new Dictionary<string, int>(form.Controls.Count, StringComparer.OrdinalIgnoreCase);

        for (var i = 0; i < form.Controls.Count; i++)
        {
            firstIndexByName.TryAdd(form.Controls[i].Name, i);
        }

        var lastSeenByName = new Dictionary<string, int>(form.Controls.Count, StringComparer.OrdinalIgnoreCase);

        for (var i = 0; i < form.Controls.Count; i++)
        {
            var control = form.Controls[i];

            if (control.Parent is null || string.Equals(control.Parent, form.Name, StringComparison.OrdinalIgnoreCase))
            {
                roots.Add(i);
                lastSeenByName[control.Name] = i;
                continue;
            }

            // Match the nearest preceding control with that name (matching pre-order nesting),
            // falling back to the first control with that name when constructed out of order.
            var parentIndex = -1;

            if (lastSeenByName.TryGetValue(control.Parent, out var preceding))
            {
                parentIndex = preceding;
            }

            else if (firstIndexByName.TryGetValue(control.Parent, out var first))
            {
                if (first != i)
                {
                    parentIndex = first;
                }

                else
                {
                    for (var p = i + 1; p < form.Controls.Count; p++)
                    {
                        if (string.Equals(form.Controls[p].Name, control.Parent, StringComparison.OrdinalIgnoreCase))
                        {
                            parentIndex = p;
                            break;
                        }
                    }
                }
            }

            if (parentIndex >= 0)
            {
                if (!childrenByIndex.TryGetValue(parentIndex, out var siblings))
                {
                    siblings = [];
                    childrenByIndex[parentIndex] = siblings;
                }

                siblings.Add(i);
            }

            lastSeenByName[control.Name] = i;
        }

        var visiting = new HashSet<int>();

        foreach (var rootIndex in roots)
        {
            AppendControl(text, 1, rootIndex, form.Controls, childrenByIndex, visiting);
        }

        text.AppendLine("</Form>");
        return text.ToString();
    }

    /// <summary>
    /// One control as an element: everything it HAS is an attribute, everything it CONTAINS is a
    /// child element. That separation is the whole reason for the tags - under the old indented
    /// dialect a container's own property and a control sitting inside it were both one level in,
    /// and only the `=` told them apart.
    ///
    /// A control with no children closes itself, which keeps the common line to one line.
    /// </summary>
    private static void AppendControl(
        StringBuilder text,
        int depth,
        int index,
        IReadOnlyList<ControlSpec> controls,
        Dictionary<int, List<int>> childrenByIndex,
        HashSet<int> visiting
    )
    {
        if (!visiting.Add(index))
        {
            return;
        }

        try
        {
            var control = controls[index];
            text
                .Append(' ', depth * IndentWidth)
                .Append('<')
                .Append(control.Type)
                .Append(" Name=\"")
                .Append(control.Name)
                .Append('"');

            if (control.Caption is not null)
            {
                text
                    .Append(" Caption=")
                    .Append(Quoted(control.Caption));
            }

            if (control.Left is { } left && control.Top is { } top)
            {
                text
                    .Append(" Left=")
                    .Append(Quoted(Number(left)))
                    .Append(" Top=")
                    .Append(Quoted(Number(top)));
            }

            if (control.Width is { } width && control.Height is { } height)
            {
                text
                    .Append(" Width=")
                    .Append(Quoted(Number(width)))
                    .Append(" Height=")
                    .Append(Quoted(Number(height)));
            }

            foreach (var property in control.Properties)
            {
                AppendAttribute(text, property);
            }

            var children = childrenByIndex.TryGetValue(index, out var found) ? found : null;

            if (children is null || children.Count == 0)
            {
                text.AppendLine(" />");
                return;
            }

            text.AppendLine(">");

            foreach (var childIndex in children)
            {
                AppendControl(text, depth + 1, childIndex, controls, childrenByIndex, visiting);
            }

            text
                .Append(' ', depth * IndentWidth)
                .Append("</")
                .Append(control.Type)
                .AppendLine(">");
        }

        finally
        {
            visiting.Remove(index);
        }
    }

    /// <summary>
    /// A property as an attribute. TEXT IS QUOTED AND EVERYTHING ELSE IS BARE, which is the
    /// owner's rule (2026-08-17) and the only spelling that survives a round trip: quoting a
    /// number the way XML does would make `Caption="True"` and a real flag identical on the way
    /// back, and the parser recovers the kind from the spelling rather than from a schema it does
    /// not have.
    /// </summary>
    private static void AppendAttribute(StringBuilder text, PropertySpec property) =>
        text
            .Append(' ')
            .Append(property.Path)
            .Append('=')
            .Append(Quoted(property.Kind switch
                {
                    PropertyValueKind.Colour when int.TryParse(property.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var ole) => SpellColour(ole),
                    _ => property.Value
                }));

    /// <summary>The bit that turns an OLE_COLOR from a colour into a question for the system.</summary>
    private const int SystemColourBit = unchecked((int)0x80000000);

    /// <summary>
    /// Win32's COLOR_ constants in plain words - the one table here that cannot be measured,
    /// because no call hands back a display name for COLOR_BTNFACE. The VALUE is always measured
    /// through GetSysColor; only the wording is written down, and it is the wording the native
    /// picker's System tab uses.
    ///
    /// One list for both surfaces. The Properties panel shows these names with their spaces
    /// ("Button Face") because a panel can afford them; the document spells the same colour with
    /// the spaces closed up (`ButtonFace`) because an attribute value that is not quoted cannot
    /// hold a space - and quoting it would make it indistinguishable from a caption.
    /// </summary>
    public static readonly IReadOnlyList<(int Index, string Name)> SystemColourNames =
    [
        (0, "Scroll Bars"),
        (1, "Desktop"),
        (2, "Active Title Bar"),
        (3, "Inactive Title Bar"),
        (4, "Menu Bar"),
        (5, "Window Background"),
        (6, "Window Frame"),
        (7, "Menu Text"),
        (8, "Window Text"),
        (9, "Active Title Bar Text"),
        (10, "Active Border"),
        (11, "Inactive Border"),
        (12, "Application Workspace"),
        (13, "Highlight"),
        (14, "Highlight Text"),
        (15, "Button Face"),
        (16, "Button Shadow"),
        (17, "Disabled Text"),
        (18, "Button Text"),
        (19, "Inactive Title Bar Text"),
        (20, "Button Highlight"),
        (21, "Button Dark Shadow"),
        (22, "Button Light Shadow"),
        (23, "Tooltip Text"),
        (24, "Tooltip"),
        (26, "Hot-Tracked Item"),
        (27, "Gradient Active Title Bar"),
        (28, "Gradient Inactive Title Bar"),
        (29, "Menu Highlight"),
        (30, "Menu Bar Background")
    ];

    /// <summary>A name as the document spells it: no spaces, no hyphens, so it is one bare token.</summary>
    private static string Compact(string name) =>
        name
            .Replace(" ", "")
            .Replace("-", "");

    /// <summary>
    /// A colour as the document spells one: `#rrggbb` for a literal, and a NAME for a system
    /// colour (the owner, 2026-08-17: "can we support both then? either hex, or by friendly
    /// name?").
    ///
    /// The name is the point rather than decoration. A system colour is not an RGB but a question
    /// - what does this machine call a button face - and `ButtonFace` keeps it a question, where
    /// `#f0f0f0` would freeze today's answer into the form and stop it following the theme. So the
    /// two spellings carry the two different things a colour can BE, and a round trip loses
    /// neither.
    ///
    /// A system index with no name of its own keeps VBA's own hex, which is honest: a document
    /// that cannot say what a value means says what it is.
    /// </summary>
    public static string SpellColour(int ole)
    {
        if ((ole & SystemColourBit) == 0)
        {
            return $"#{ole & 0xFF:x2}{(ole >> 8) & 0xFF:x2}{(ole >> 16) & 0xFF:x2}";
        }

        var index = ole & 0xFF;

        foreach (var (known, name) in SystemColourNames)
        {
            if (known == index)
            {
                return Compact(name);
            }
        }

        return $"&H{(uint)ole:X8}&";
    }

    /// <summary>
    /// A system colour by name, or null when the word names none. Spaces, hyphens and case are all
    /// forgiven, so `ButtonFace`, `Button Face` and `buttonface` are one colour - the document
    /// writes the compact form and a developer may type whichever they remember.
    /// </summary>
    public static int? ReadColourName(string spelled)
    {
        var wanted = Compact(spelled.Trim());

        foreach (var (index, name) in SystemColourNames)
        {
            if (string.Equals(Compact(name), wanted, StringComparison.OrdinalIgnoreCase))
            {
                return SystemColourBit | index;
            }
        }

        return null;
    }

    /// <summary>
    /// A `#rrggbb` or `#rgb` as the number the model stores. OLE_COLOR keeps blue-green-red where
    /// CSS reads red-green-blue, which is the whole of the arithmetic and the whole of the reason
    /// nobody should write it twice. Null when the text is not a `#` colour at all.
    /// </summary>
    public static int? ReadColour(string spelled)
    {
        var text = spelled.Trim();

        if (text.Length < 4 || text[0] != '#')
        {
            return null;
        }

        var digits = text[1..];

        if (digits.Length == 3)
        {
            // #abc is #aabbcc, the shorthand every stylesheet takes.
            digits = string.Concat(digits.Select(character => new string(character, 2)));
        }

        return digits.Length == 6
            && int.TryParse(digits, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var rgb)
            ? ((rgb & 0xFF) << 16) | (rgb & 0xFF00) | ((rgb >> 16) & 0xFF)
            : null;
    }

    private static string Quoted(string value)
    {
        var needsEscape = false;

        for (var i = 0; i < value.Length; i++)
        {
            var ch = value[i];

            if (ch == '"' || ch < ' ' || ch == '\u007F' || (ch == '&' && i + 1 < value.Length && value[i + 1] == '#'))
            {
                needsEscape = true;
                break;
            }
        }

        if (!needsEscape)
        {
            return $"\"{value}\"";
        }

        var builder = new StringBuilder(value.Length + 12);
        builder.Append('"');

        for (var i = 0; i < value.Length; i++)
        {
            var ch = value[i];

            if (ch == '"')
            {
                builder.Append("\"\"");
            }

            else if (ch == '&' && i + 1 < value.Length && value[i + 1] == '#')
            {
                builder.Append("&#38;");
            }

            else if (ch < ' ' || ch == '\u007F')
            {
                builder
                    .Append("&#")
                    .Append(((int)ch).ToString(CultureInfo.InvariantCulture))
                    .Append(';');
            }

            else
            {
                builder.Append(ch);
            }
        }

        builder.Append('"');
        return builder.ToString();
    }

    private static string Number(double value) => value.ToString(CultureInfo.InvariantCulture);

    // ------------------------------------------------------------------ parsing

    /// <summary>
    /// Every finding in a document, tolerantly - the squiggles' source. Parse stops at the
    /// first refusal because the apply's all-or-nothing promise depends on it; this collects
    /// them ALL, and the strict parser stays the ONE grammar: each refusal's line is blanked
    /// and the parse re-run, so a lint can never disagree with Parse about what is wrong,
    /// only continue past it. A blanked container orphans its children, and their findings
    /// are real - those lines ARE under nothing once the container line is bad. Semantic
    /// warnings - what an apply would note and skip - ride on the spec that survives.
    /// </summary>
    public static IReadOnlyList<FormMarkupFinding> Lint(string text)
    {
        ArgumentNullException.ThrowIfNull(text);

        var findings = new List<FormMarkupFinding>();
        var lines = text
            .Replace("\r\n", "\n")
            .Split('\n');
        FormSpec? spec = null;
        List<int>? controlLines = null;

        // Bounded by the line count: every round either parses or retires one line (or one multi-line tag).
        for (
            var attempt = 0;
            attempt <= lines.Length;
            attempt++
        )
        {
            try
            {
                var captured = new List<int>();
                spec = ParseCore(string.Join("\n", lines), captured);
                controlLines = captured;
                break;
            }

            catch (FormMarkupException refused)
            {
                findings.Add(new FormMarkupFinding(refused.Line, refused.Reason, FormMarkupSeverity.Error));

                if (refused.Line < 1 || refused.Line > lines.Length)
                {
                    break;
                }

                var startIdx = refused.Line - 1;
                var endIdx = Math.Clamp(Math.Max(refused.Line, refused.EndLine) - 1, startIdx, lines.Length - 1);
                var anyNonEmpty = false;

                for (var idx = startIdx; idx <= endIdx; idx++)
                {
                    if (lines[idx].Length > 0)
                    {
                        anyNonEmpty = true;
                        break;
                    }
                }

                if (!anyNonEmpty)
                {
                    break;
                }

                // Blanking a broken root <Form> opening tag, a misspelled/deleted <Form> with no
                // later <Form> tag, a trailing tag after </Form>, or an unclosed tag/comment at EOF
                // would cascade O(L^2) errors across every remaining line of the document.
                static bool IsFormOpenLine(string candidate)
                {
                    var trimmed = candidate.TrimStart();
                    return trimmed.StartsWith("<Form", StringComparison.OrdinalIgnoreCase)
                        && (trimmed.Length == 5 || char.IsWhiteSpace(trimmed[5]) || trimmed[5] is '>' or '/');
                }

                var stopCascade = IsFormOpenLine(lines[startIdx])
                    || refused.Reason.Contains("never close", StringComparison.Ordinal)
                    || refused.Reason.Contains(
                        "one Form per document; nothing follows </Form>",
                        StringComparison.Ordinal
                    );

                if (
                    !stopCascade
                    && string.Equals(refused.Reason, "the document opens with a <Form> tag", StringComparison.Ordinal)
                )
                {
                    var hasFormAhead = false;

                    for (var idx = endIdx + 1; idx < lines.Length; idx++)
                    {
                        if (IsFormOpenLine(lines[idx]))
                        {
                            hasFormAhead = true;
                            break;
                        }
                    }

                    stopCascade = !hasFormAhead;
                }

                if (stopCascade)
                {
                    break;
                }

                for (var idx = startIdx; idx <= endIdx; idx++)
                {
                    lines[idx] = string.Empty;
                }
            }
        }

        if (spec is null)
        {
            return findings;
        }

        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { spec.Name };
        var takenScoped = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        for (var index = 0; index < spec.Controls.Count; index++)
        {
            var control = spec.Controls[index];
            var controlLine = controlLines is not null && index < controlLines.Count ? controlLines[index] : 1;

            var isScopedChild = string.Equals(control.Type, "Page", StringComparison.OrdinalIgnoreCase)
                || string.Equals(control.Type, "Tab", StringComparison.OrdinalIgnoreCase);
            var added = isScopedChild
                ? takenScoped.Add($"{control.Parent ?? string.Empty}\0{control.Name}")
                : taken.Add(control.Name);

            if (!added)
            {
                findings.Add(
                    new FormMarkupFinding(
                        controlLine,
                        $"the name '{control.Name}' is already taken on this form",
                        FormMarkupSeverity.Error
                    )
                );
            }

            if (
                !string.Equals(control.Type, "Page", StringComparison.OrdinalIgnoreCase)
                && !ToolboxTypes.Contains(control.Type)
                && !control.Properties.Any(p => string.Equals(p.Path, "ProgId", StringComparison.OrdinalIgnoreCase))
            )
            {
                findings.Add(
                    new FormMarkupFinding(
                        controlLine,
                        $"'{control.Type}' is not a toolbox kind and no ProgId line names one, so an apply would skip it",
                        FormMarkupSeverity.Warning
                    )
                );
            }
        }

        return [.. findings.OrderBy(finding => finding.Line)];
    }

    /// <summary>
    /// A name MSForms will take for a control, which is VBA's own identifier rule: a letter
    /// first, then letters, digits and underscores, up to forty characters.
    /// </summary>
    public static bool IsIdentifier(string name) =>
        name.Length is > 0
            and <= 40 && char.IsLetter(name[0]) && name.All(letter => char.IsLetterOrDigit(letter) || letter == '_');

    /// <summary>The toolbox spellings the dialect commits to - the same set the printer
    /// writes and an apply resolves without a ProgId line.</summary>
    private static readonly HashSet<string> ToolboxTypes =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "Label",
        "TextBox",
        "ComboBox",
        "ListBox",
        "CheckBox",
        "OptionButton",
        "ToggleButton",
        "Frame",
        "CommandButton",
        "TabStrip",
        "MultiPage",
        "Page",
        "Tab",
        "ScrollBar",
        "SpinButton",
        "Image"
    ];

    /// <summary>
    /// Reads a whole document, or refuses it with the line that is wrong. Nothing partial: an
    /// apply built on this can promise that a document with an error changes nothing.
    /// </summary>
    public static FormSpec Parse(string text) => ParseCore(text, null);

    private static FormSpec ParseCore(string text, List<int>? controlLines)
    {
        ArgumentNullException.ThrowIfNull(text);

        var tags = ScanTags(text);

        if (tags.Count == 0)
        {
            throw new FormMarkupException(1, "the document is empty; it opens with a <Form> tag");
        }

        FormSpec? built = null;
        var controls = new List<ControlSpec>();

        // What each open element is, innermost last. [0] is the form.
        var stack = new List<(string Name, string Type, int Line)>();
        var closed = false;

        foreach (var tag in tags)
        {
            if (closed)
            {
                throw new FormMarkupException(tag.Line, "one Form per document; nothing follows </Form>", tag.EndLine);
            }

            if (tag.IsClose)
            {
                if (stack.Count == 0)
                {
                    throw new FormMarkupException(tag.Line, $"</{tag.Name}> closes nothing", tag.EndLine);
                }

                var open = stack[^1];

                if (!string.Equals(open.Type, tag.Name, StringComparison.OrdinalIgnoreCase))
                {
                    throw new FormMarkupException(
                        tag.Line,
                        $"</{tag.Name}> closes a <{open.Type}>; tags nest, they do not overlap",
                        tag.EndLine
                    );
                }

                stack.RemoveAt(stack.Count - 1);
                closed = stack.Count == 0;
                continue;
            }

            if (stack.Count == 0)
            {
                if (!string.Equals(tag.Name, "Form", StringComparison.OrdinalIgnoreCase))
                {
                    throw new FormMarkupException(tag.Line, "the document opens with a <Form> tag", tag.EndLine);
                }

                (
                    string FormName,
                    string? Caption,
                    double? Left,
                    double? Top,
                    double? Width,
                    double? Height,
                    List<PropertySpec> Properties
                ) formAttrs;

                try
                {
                    formAttrs = ReadAttributes(tag, isForm: true);
                }

                catch (FormMarkupException ex) when (ex.EndLine < tag.EndLine)
                {
                    throw new FormMarkupException(ex.Line, ex.Reason, tag.EndLine);
                }

                built = new FormSpec(
                    formAttrs.FormName,
                    formAttrs.Caption,
                    formAttrs.Width,
                    formAttrs.Height,
                    formAttrs.Properties,
                    controls
                );

                if (tag.SelfCloses)
                {
                    closed = true;
                    continue;
                }

                stack.Add((formAttrs.FormName, "Form", tag.Line));
                continue;
            }

            if (string.Equals(tag.Name, "Form", StringComparison.OrdinalIgnoreCase))
            {
                throw new FormMarkupException(tag.Line, "one Form per document; a Form holds no Form", tag.EndLine);
            }

            var owner = stack[^1];
            RefuseBadContainment(owner.Type, tag.Name, tag.Line, tag.EndLine);

            (
                string Name,
                string? Caption,
                double? Left,
                double? Top,
                double? Width,
                double? Height,
                List<PropertySpec> Properties
            ) ctrlAttrs;

            try
            {
                ctrlAttrs = ReadAttributes(tag, isForm: false);
            }

            catch (FormMarkupException ex) when (ex.EndLine < tag.EndLine)
            {
                throw new FormMarkupException(ex.Line, ex.Reason, tag.EndLine);
            }

            controls.Add(
                new ControlSpec(
                    tag.Name,
                    ctrlAttrs.Name,
                    ctrlAttrs.Caption,
                    ctrlAttrs.Left,
                    ctrlAttrs.Top,
                    ctrlAttrs.Width,
                    ctrlAttrs.Height,
                    stack.Count == 1 ? null : owner.Name,
                    ctrlAttrs.Properties
                )
            );
            controlLines?.Add(tag.Line);

            if (!tag.SelfCloses)
            {
                stack.Add((ctrlAttrs.Name, tag.Name, tag.Line));
            }
        }

        if (built is null)
        {
            throw new FormMarkupException(1, "the document is empty; it opens with a <Form> tag");
        }

        if (stack.Count > 0)
        {
            throw new FormMarkupException(stack[^1].Line, $"<{stack[^1].Type}> is never closed");
        }

        return built;
    }

    /// <summary>
    /// The containment rules, unchanged by the move to tags because they are MSForms' rules
    /// rather than the syntax's: a MultiPage holds Pages, a TabStrip holds Tabs, a Page sits on a
    /// MultiPage and a Tab on a TabStrip, and nothing else contains anything.
    /// </summary>
    private static void RefuseBadContainment(string ownerType, string childType, int line, int endLine)
    {
        if (
            string.Equals(ownerType, "MultiPage", StringComparison.OrdinalIgnoreCase)
            && !string.Equals(childType, "Page", StringComparison.OrdinalIgnoreCase)
        )
        {
            throw new FormMarkupException(line, "a MultiPage holds Pages; controls go on a Page", endLine);
        }

        // A TabStrip holds TABS and nothing else: what sits over its face belongs to the form,
        // because MSForms draws a strip over one set of controls and swaps them in code.
        if (
            string.Equals(ownerType, "TabStrip", StringComparison.OrdinalIgnoreCase)
            && !string.Equals(childType, "Tab", StringComparison.OrdinalIgnoreCase)
        )
        {
            throw new FormMarkupException(
                line,
                "a TabStrip holds Tabs; a control over its face belongs to the form",
                endLine
            );
        }

        if (
            string.Equals(childType, "Tab", StringComparison.OrdinalIgnoreCase)
            && !string.Equals(ownerType, "TabStrip", StringComparison.OrdinalIgnoreCase)
        )
        {
            throw new FormMarkupException(line, "a Tab sits under a TabStrip", endLine);
        }

        if (
            string.Equals(childType, "Page", StringComparison.OrdinalIgnoreCase)
            && !string.Equals(ownerType, "MultiPage", StringComparison.OrdinalIgnoreCase)
        )
        {
            throw new FormMarkupException(line, "a Page sits under a MultiPage", endLine);
        }

        if (!string.Equals(ownerType, "Form", StringComparison.OrdinalIgnoreCase) && !Containers.Contains(ownerType))
        {
            throw new FormMarkupException(
                line,
                $"a {ownerType} holds no controls; only Frame, MultiPage, Page and TabStrip contain",
                endLine
            );
        }
    }

    /// <summary>
    /// One element's attributes, split into the six the header owns and the rest, which are
    /// properties. `Name` is required and is the identity everything else keys on.
    /// </summary>
    private static (
        string Name,
        string? Caption,
        double? Left,
        double? Top,
        double? Width,
        double? Height,
        List<PropertySpec> Properties
    ) ReadAttributes(Tag tag, bool isForm)
    {
        string? name = null;
        string? caption = null;
        double? left = null;
        double? top = null;
        double? width = null;
        double? height = null;
        var properties = new List<PropertySpec>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var attribute in tag.Attributes)
        {
            if (!seen.Add(attribute.Name))
            {
                throw new FormMarkupException(attribute.Line, $"{attribute.Name} is set twice on this <{tag.Name}>");
            }

            switch (attribute.Name.ToUpperInvariant())
            {
                // Name and Caption are TEXT, and text is quoted - the same rule the properties
                // keep, and the reason `Caption=maybe` is a refusal rather than a caption reading
                // "maybe". Without this the two structural strings were the one place a bare word
                // slipped through.
                case "NAME":
                    name = RequireQuoted(attribute);
                    continue;

                case "CAPTION":
                    caption = RequireQuoted(attribute);
                    continue;

                case "LEFT" when !isForm:
                    left = ReadNumber(attribute);
                    continue;

                case "TOP" when !isForm:
                    top = ReadNumber(attribute);
                    continue;

                case "WIDTH":
                    width = ReadNumber(attribute);
                    continue;

                case "HEIGHT":
                    height = ReadNumber(attribute);
                    continue;

                default:
                    properties.Add(ReadValue(attribute));
                    continue;
            }
        }

        if (name is null)
        {
            throw new FormMarkupException(tag.Line, $"a <{tag.Name}> needs a Name");
        }

        if (!IsIdentifier(name))
        {
            throw new FormMarkupException(
                tag.Line,
                $"{name} is not a name a control can take; letters, digits and _, not starting with a digit"
            );
        }

        if ((left is null) != (top is null))
        {
            throw new FormMarkupException(tag.Line, "Left and Top come together or not at all");
        }

        if ((width is null) != (height is null))
        {
            throw new FormMarkupException(tag.Line, "Width and Height come together or not at all");
        }

        return (name, caption, left, top, width, height, properties);
    }

    private static string RequireQuoted(Attribute attribute) =>
        attribute.Quoted
            ? attribute.Value
            : throw new FormMarkupException(
                attribute.Line,
                $"{attribute.Name} is not a value: {attribute.Name} takes quoted text"
            );

    private static double ReadNumber(Attribute attribute) =>
        double.TryParse(attribute.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)
            && double.IsFinite(value)
            ? value
            : throw new FormMarkupException(attribute.Line, $"{attribute.Name} takes a number");

    /// <summary>
    /// One attribute as a property, with its KIND recovered from the spelling. Quoted is text and
    /// nothing else is - which is the whole reason the printer leaves numbers bare, and the reason
    /// `Caption="True"` is a caption while `Enabled=True` is a flag.
    /// </summary>
    private static bool IsColourProperty(string name) =>
        name.EndsWith("Color", StringComparison.OrdinalIgnoreCase)
            || name.EndsWith("Colour", StringComparison.OrdinalIgnoreCase);

    private static PropertySpec ReadValue(Attribute attribute)
    {
        var spelled = attribute.Value;

        if (spelled.Length == 0)
        {
            return new PropertySpec(attribute.Name, string.Empty, PropertyValueKind.Text);
        }

        // Preserve quoted strings verbatim so Value="true", Tag=" false ", or Tag=" 42 " never
        // lose case or whitespace; quoted values only classify as Flag when they match the printer's
        // exact "True"/"False" spelling, and as Number when there is no surrounding whitespace.
        if (attribute.Quoted)
        {
            if (
                string.Equals(spelled, "True", StringComparison.Ordinal)
                || string.Equals(spelled, "False", StringComparison.Ordinal)
            )
            {
                return new PropertySpec(attribute.Name, spelled, PropertyValueKind.Flag);
            }
        }

        else if (bool.TryParse(spelled, out var flag))
        {
            return new PropertySpec(attribute.Name, flag ? "True" : "False", PropertyValueKind.Flag);
        }

        // Only interpret colour spellings on colour properties or unquoted values so quoted text
        // properties (PasswordChar="#", Tag="&Help", GroupName="Desktop", Value="#bad") round-trip
        // losslessly without failing to parse or being rewritten to OLE_COLOR integers.
        var parseColour = !attribute.Quoted || IsColourProperty(attribute.Name);

        if (parseColour && spelled[0] == '#')
        {
            return ReadColour(spelled) is { } rgb
                ? new PropertySpec(attribute.Name, rgb.ToString(CultureInfo.InvariantCulture), PropertyValueKind.Colour)
                : throw new FormMarkupException(attribute.Line, $"{spelled} is not a #rrggbb color");
        }

        if (parseColour && spelled.StartsWith("&H", StringComparison.OrdinalIgnoreCase))
        {
            var digits = spelled.TrimEnd('&')[2..];

            if (
                digits.Length is 0
                    or > 8 || !long.TryParse(digits, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var hex)
            )
            {
                throw new FormMarkupException(attribute.Line, $"{spelled} is not a &H hex number");
            }

            return new PropertySpec(
                attribute.Name,
                ((int)(uint)hex).ToString(CultureInfo.InvariantCulture),
                PropertyValueKind.Colour
            );
        }

        const NumberStyles StrictFloat = NumberStyles.AllowLeadingSign
            | NumberStyles.AllowDecimalPoint
            | NumberStyles.AllowExponent;

        if (
            double.TryParse(spelled, StrictFloat, CultureInfo.InvariantCulture, out var numeric)
            && double.IsFinite(numeric)
        )
        {
            return new PropertySpec(attribute.Name, spelled, PropertyValueKind.Number);
        }

        if (parseColour && ReadColourName(spelled) is { } named)
        {
            return new PropertySpec(
                attribute.Name,
                named.ToString(CultureInfo.InvariantCulture),
                PropertyValueKind.Colour
            );
        }

        return new PropertySpec(attribute.Name, spelled, PropertyValueKind.Text);
    }

    // ------------------------------------------------------------------ the scanner

    /// <summary>An element as the scanner found it. A close tag carries no attributes.</summary>
    private readonly record struct Tag(
        string Name,
        bool IsClose,
        bool SelfCloses,
        List<Attribute> Attributes,
        int Line,
        int EndLine
    );

    /// <summary>One attribute. `Quoted` is what tells TEXT from everything else, which is why the
    /// printer never quotes a number: the kind is recovered from the spelling.</summary>
    private readonly record struct Attribute(string Name, string Value, bool Quoted, int Line);

    /// <summary>
    /// Every tag in the document, in order. Comments are skipped, whitespace between tags is
    /// ignored, and anything ELSE between tags is refused - a value typed as element content
    /// rather than as an attribute would otherwise vanish without a word.
    /// </summary>
    private static List<Tag> ScanTags(string text)
    {
        var tags = new List<Tag>();
        var line = 1;
        var at = 0;

        while (at < text.Length)
        {
            var open = text.IndexOf('<', at);

            if (open < 0)
            {
                RefuseStrayText(text, at, text.Length, ref line);
                break;
            }

            RefuseStrayText(text, at, open, ref line);

            if (
                text
                    .AsSpan(open)
                    .StartsWith("<!--")
            )
            {
                var end = text.IndexOf("-->", open + 4, StringComparison.Ordinal);

                if (end < 0)
                {
                    throw new FormMarkupException(line, "a comment opens and never closes");
                }

                for (var i = open; i < end; i++)
                {
                    if (text[i] == '\n')
                    {
                        line++;
                    }
                }

                at = end + 3;
                continue;
            }

            var tagLine = line;
            var body = new StringBuilder();
            var inQuotes = false;
            var cursor = open + 1;
            var closedTag = false;

            while (cursor < text.Length)
            {
                var character = text[cursor];

                if (character == '\n')
                {
                    line++;
                }

                if (character == '"')
                {
                    // A doubled quote inside a quoted value is one quote, as it is in VBA.
                    if (inQuotes && cursor + 1 < text.Length && text[cursor + 1] == '"')
                    {
                        body.Append("\"\"");
                        cursor += 2;
                        continue;
                    }

                    inQuotes = !inQuotes;
                }

                else if (character == '>' && !inQuotes)
                {
                    closedTag = true;
                    cursor++;
                    break;
                }

                body.Append(character);
                cursor++;
            }

            if (!closedTag)
            {
                throw new FormMarkupException(tagLine, "a tag opens and never closes");
            }

            try
            {
                tags.Add(ReadTag(body.ToString(), tagLine, line));
            }

            catch (FormMarkupException ex) when (ex.EndLine < line)
            {
                throw new FormMarkupException(ex.Line, ex.Reason, line);
            }

            at = cursor;
        }

        return tags;
    }

    private static void RefuseStrayText(string text, int from, int to, ref int line)
    {
        for (var i = from; i < to; i++)
        {
            if (text[i] == '\n')
            {
                line++;
            }

            else if (!char.IsWhiteSpace(text[i]))
            {
                throw new FormMarkupException(
                    line,
                    "text between tags says nothing here; a value belongs in an attribute"
                );
            }
        }
    }

    /// <summary>The inside of one `&lt;...&gt;`: a name, then attributes.</summary>
    private static Tag ReadTag(string body, int line, int endLine)
    {
        var trimmed = body.Trim();

        if (trimmed.Length == 0)
        {
            throw new FormMarkupException(line, "an empty tag names nothing");
        }

        var isClose = trimmed[0] == '/';

        if (isClose)
        {
            trimmed = trimmed[1..].Trim();
        }

        var selfCloses = !isClose && trimmed.EndsWith('/');

        if (selfCloses)
        {
            trimmed = trimmed[..^1].TrimEnd();
        }

        var nameEnd = 0;

        while (nameEnd < trimmed.Length && !char.IsWhiteSpace(trimmed[nameEnd]))
        {
            nameEnd++;
        }

        var name = trimmed[..nameEnd];

        if (name.Length == 0 || !IsIdentifier(name))
        {
            throw new FormMarkupException(line, $"<{trimmed}> does not open with a control kind");
        }

        var attributes = new List<Attribute>();
        var rest = trimmed[nameEnd..];

        if (isClose)
        {
            if (rest.Trim().Length > 0)
            {
                throw new FormMarkupException(line, $"</{name}> takes no attributes");
            }

            return new Tag(name, true, false, attributes, line, endLine);
        }

        var at = 0;

        while (at < rest.Length)
        {
            while (at < rest.Length && char.IsWhiteSpace(rest[at]))
            {
                at++;
            }

            if (at >= rest.Length)
            {
                break;
            }

            var start = at;

            while (at < rest.Length && (char.IsLetterOrDigit(rest[at]) || rest[at] == '_' || rest[at] == '.'))
            {
                at++;
            }

            var attributeName = rest[start..at];

            if (attributeName.Length == 0)
            {
                throw new FormMarkupException(line, $"{rest[at..].Trim()} is not an attribute");
            }

            while (at < rest.Length && char.IsWhiteSpace(rest[at]))
            {
                at++;
            }

            if (at >= rest.Length || rest[at] != '=')
            {
                throw new FormMarkupException(line, $"{attributeName} is missing its value");
            }

            at++;

            while (at < rest.Length && char.IsWhiteSpace(rest[at]))
            {
                at++;
            }

            if (at >= rest.Length)
            {
                throw new FormMarkupException(line, $"{attributeName} is missing its value");
            }

            if (rest[at] == '"')
            {
                at++;
                var value = new StringBuilder();
                var done = false;

                while (at < rest.Length)
                {
                    if (rest[at] == '"')
                    {
                        if (at + 1 < rest.Length && rest[at + 1] == '"')
                        {
                            value.Append('"');
                            at += 2;
                            continue;
                        }

                        at++;
                        done = true;
                        break;
                    }

                    if (rest[at] == '&' && at + 2 < rest.Length && rest[at + 1] == '#')
                    {
                        if (TryReadNumericEntity(rest, at, out var decoded, out var nextAt))
                        {
                            value.Append(decoded);
                            at = nextAt;
                            continue;
                        }
                    }

                    value.Append(rest[at]);
                    at++;
                }

                if (!done)
                {
                    throw new FormMarkupException(line, "a quote opens and never closes");
                }

                attributes.Add(new Attribute(attributeName, value.ToString(), true, line));
                continue;
            }

            var bareStart = at;

            while (at < rest.Length && !char.IsWhiteSpace(rest[at]))
            {
                at++;
            }

            attributes.Add(new Attribute(attributeName, rest[bareStart..at], false, line));
        }

        return new Tag(name, false, selfCloses, attributes, line, endLine);
    }

    private static bool TryReadNumericEntity(string text, int start, out string decoded, out int nextIndex)
    {
        decoded = string.Empty;
        nextIndex = start;

        var pos = start + 2;
        var isHex = pos < text.Length && (text[pos] == 'x' || text[pos] == 'X');

        if (isHex)
        {
            pos++;
        }

        var digitsStart = pos;

        while (
            pos < text.Length
            && pos - digitsStart < 7
            && (isHex ? Uri.IsHexDigit(text[pos]) : char.IsAsciiDigit(text[pos]))
        )
        {
            pos++;
        }

        if (pos == digitsStart || pos >= text.Length || text[pos] != ';')
        {
            return false;
        }

        var span = text.AsSpan(digitsStart, pos - digitsStart);
        var style = isHex ? NumberStyles.HexNumber : NumberStyles.None;

        if (
            !int.TryParse(span, style, CultureInfo.InvariantCulture, out var codePoint)
            || codePoint < 0
            || codePoint > 0x10FFFF
            || (codePoint >= 0xD800 && codePoint <= 0xDFFF)
        )
        {
            return false;
        }

        decoded = char.ConvertFromUtf32(codePoint);
        nextIndex = pos + 1;
        return true;
    }
}

/// <summary>A form as the markup describes it. Controls are flat, with parent NAMES - the
/// designer walk's own shape, and the shape a name-keyed diff wants.</summary>
public sealed record FormSpec(
    string Name,
    string? Caption,
    double? Width,
    double? Height,
    IReadOnlyList<PropertySpec> Properties,
    IReadOnlyList<ControlSpec> Controls
);

public sealed record ControlSpec(
    string Type,
    string Name,
    string? Caption,
    double? Left,
    double? Top,
    double? Width,
    double? Height,
    string? Parent,
    IReadOnlyList<PropertySpec> Properties
);

/// <summary>One `Path = value` line. The kind survives so the apply side writes the type the
/// developer spelled rather than re-guessing it.</summary>
public sealed record PropertySpec(string Path, string Value, PropertyValueKind Kind);

public enum PropertyValueKind
{
    Text,
    Number,
    Flag,

    /// <summary>A colour: carried as the decimal the model stores, spelled `#rrggbb` - or the
    /// VBA hex where the value is a system colour, which has no honest `#`. It applies as a
    /// number like any other; the kind exists so the PRINTER knows to spell it.</summary>
    Colour
}

/// <summary>A refusal with the line that earned it. Parsing is all-or-nothing, so an apply
/// built on it can promise that a document with an error changes nothing.</summary>
public sealed class FormMarkupException(int line, string message, int endLine = 0) : Exception(
    $"line {line}: {message}"
)
{
    public int Line { get; } = line;

    /// <summary>The closing line of a multi-line tag when the error spans lines, or Line otherwise.</summary>
    public int EndLine { get; } = endLine >= line ? endLine : line;

    /// <summary>The reason alone, for a finding that carries the line separately.</summary>
    public string Reason { get; } = message;
}

/// <summary>One lint finding: the line, the reason, and how hard it is wrong. An Error is
/// what Parse refuses - an apply of this document changes nothing; a Warning is what an
/// apply would note and skip.</summary>
public sealed record FormMarkupFinding(int Line, string Message, FormMarkupSeverity Severity);

public enum FormMarkupSeverity
{
    Error,
    Warning
}
