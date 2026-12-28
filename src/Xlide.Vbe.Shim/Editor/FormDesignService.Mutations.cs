using System.Runtime.InteropServices;
using Xlide.Vbe.Core.Forms;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// The PRODUCT side of the form markup: a UserForm walked into Core's FormSpec and printed as
/// text, for the markup tab. The api door's designer routes carry the rich diagnostic walk
/// (every colour, every font) and the mutations; this walk is the narrow one the markup layer
/// speaks - identity, containment, geometry, caption - because an unspoken property is one an
/// apply can never erase (docs/userform-designer.md, the markup layer).
///
/// Some plumbing here mirrors the debug partial's (the item basis probe, the tolerant reads).
/// Duplicated for now rather than shared, because the debug side lives inside #if DEBUG and a
/// Release build must carry THIS: the markup tab is product surface. Unifying them is part of
/// finishing M2.
/// </summary>
internal static partial class FormDesignService
{
    internal sealed record ApplyOutcome(
        bool Ok,
        IReadOnlyList<string> Added,
        IReadOnlyList<string> Removed,
        int Set,
        string? Refused,
        IReadOnlyList<string> Notes,
        bool ParseFailed
    );

    /// <summary>
    /// Applies a markup document to the live form as a NAME-KEYED DIFF: controls only in the
    /// markup are added, controls only in the model are removed, matched controls take their
    /// header geometry, caption and property lines. A changed type or container is a
    /// remove-and-add, which is also the truth of what it means.
    /// </summary>
    public static ApplyOutcome ApplyMarkup(DispatchObject component, string module, string markup)
    {
        FormSpec wanted;

        try
        {
            wanted = FormMarkup.Parse(markup);
        }

        catch (FormMarkupException refused)
        {
            return new ApplyOutcome(
                false,
                [],
                [],
                0,
                $"the markup did not parse, so nothing was applied: {refused.Message}",
                [],
                true
            );
        }

        static string ScopedKey(ControlSpec spec) =>
            string.Equals(spec.Type, "Tab", StringComparison.OrdinalIgnoreCase)
                || string.Equals(spec.Type, "Page", StringComparison.OrdinalIgnoreCase)
                ? $"{spec.Parent ?? string.Empty}\0{spec.Name}"
                : spec.Name;

        // Reject duplicate control names before opening the live designer window so an invalid
        // document neither materialises the native designer nor leaves the Toolbox open.
        var clash = wanted.Controls
            .GroupBy(ScopedKey, StringComparer.OrdinalIgnoreCase)
            .FirstOrDefault(group => group.Count() > 1);

        if (clash is not null)
        {
            var clashName = clash.First().Name;
            return new ApplyOutcome(
                false,
                [],
                [],
                0,
                $"the name '{clashName}' is used {clash.Count()} times, so nothing was applied"
                    + " - a name is one control on a form",
                [],
                true
            );
        }

        if (IsDesignerAccessBlocked(component))
        {
            return new ApplyOutcome(
                false,
                [],
                [],
                0,
                "Cannot apply form changes while the project or a UserForm is running.",
                [],
                false
            );
        }

        var added = new List<string>();
        var removed = new List<string>();
        var removedSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var setCount = 0;
        var notes = new List<string>();
        var controlsByName = new Dictionary<string, DispatchObject>(StringComparer.OrdinalIgnoreCase);
        DispatchObject? designer = null;
        ApplyOutcome outcome;

        try
        {
            designer = OpenDesigner(component);

            if (designer is null)
            {
                return new ApplyOutcome(false, [], [], 0, $"{module} has no designer", [], false);
            }

            // Identity and containment only: the diff matches by NAME and writes the document's own
            // property lines, so reading what the form currently holds for each of them would be a
            // walk whose answer the apply is about to overwrite.
            var walked = new List<DesignRow>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Walk(
                designer,
                null,
                string.Empty,
                walked,
                seen,
                0,
                new WalkContext(null, default, IdentityOnly: true, IncludeTabs: true)
            );
            var current = walked
                .Select(row => row.Spec)
                .ToList();

            var currentByName = current.ToDictionary(ScopedKey, StringComparer.OrdinalIgnoreCase);
            var wantedByName = wanted.Controls.ToDictionary(ScopedKey, StringComparer.OrdinalIgnoreCase);

            // The form's own header and properties first: caption, size, property lines.
            if (wanted.Caption is { } formCaption)
            {
                SetPropertyOnTarget(component, designer, null, "Caption", formCaption, "text", readBack: false);
                setCount++;
            }

            if (wanted.Width is { } formWidth)
            {
                SetPropertyOnTarget(
                    component,
                    designer,
                    null,
                    "Width",
                    FormatNumber(formWidth),
                    "number",
                    readBack: false
                );
                setCount++;
            }

            if (wanted.Height is { } formHeight)
            {
                SetPropertyOnTarget(
                    component,
                    designer,
                    null,
                    "Height",
                    FormatNumber(formHeight),
                    "number",
                    readBack: false
                );
                setCount++;
            }

            foreach (var property in wanted.Properties)
            {
                SetPropertyOnTarget(component, designer, null, property.Path, property.Value, null, readBack: false);
                setCount++;
            }

            // Removals before additions, so a name moving container or kind frees itself first.
            // Pages are the MultiPage's own; the diff neither creates nor removes one (a page
            // set that disagrees is reported rather than half-applied).
            foreach (var row in current)
            {
                var rowKey = ScopedKey(row);
                var isPage = string.Equals(row.Type, "Page", StringComparison.OrdinalIgnoreCase);
                var match = wantedByName.TryGetValue(rowKey, out var spec) ? spec : null;
                var stays = match is not null
                    && string.Equals(match.Type, row.Type, StringComparison.OrdinalIgnoreCase)
                    && SameParent(match, row, module);

                if (isPage)
                {
                    if (match is null)
                    {
                        notes.Add($"{row.Name}: pages belong to their MultiPage; the diff does not remove one");
                    }

                    continue;
                }

                // A TAB leaves its strip's own Tabs collection - it is not in any Controls
                // collection, so the ordinary removal cannot find it.
                if (string.Equals(row.Type, "Tab", StringComparison.OrdinalIgnoreCase))
                {
                    if (!stays && RemoveTab(designer, row.Parent, row.Name))
                    {
                        removed.Add(row.Name);
                        removedSet.Add(rowKey);
                    }

                    continue;
                }

                if (!stays)
                {
                    if (RemoveControl(designer, row.Name))
                    {
                        removed.Add(row.Name);
                        removedSet.Add(rowKey);
                    }
                }
            }

            // Collect surviving controls and pages once after removals so property writes do O(1)
            // lookup instead of repeating a recursive COM walk per property.
            CollectControlsByName(designer, controlsByName, 0);

            // Additions and updates, in document order so containers exist before their children.
            // Track the most recently visited Page key by its short name so children added under
            // MultiPage2's Page1 resolve to MultiPage2\0Page1 instead of MultiPage1\0Page1.
            var activePageKeyByName = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            foreach (var spec in wanted.Controls)
            {
                var specKey = ScopedKey(spec);
                var isPage = string.Equals(spec.Type, "Page", StringComparison.OrdinalIgnoreCase);
                var isTab = string.Equals(spec.Type, "Tab", StringComparison.OrdinalIgnoreCase);

                if (isPage)
                {
                    activePageKeyByName[spec.Name] = specKey;
                }

                var lookupKey = isPage ? specKey : spec.Name;
                var match = currentByName.TryGetValue(specKey, out var row) ? row : null;
                var survived = match is not null
                    && string.Equals(match.Type, spec.Type, StringComparison.OrdinalIgnoreCase)
                    && SameParent(spec, match, module)
                    && !removedSet.Contains(ScopedKey(match))
                    && (isTab || controlsByName.ContainsKey(lookupKey));

                if (isPage && match is null)
                {
                    notes.Add($"{spec.Name}: pages belong to their MultiPage; the diff does not add one");
                    continue;
                }

                // A TAB is its strip's, and unlike a page the diff DOES make one: Tabs.Add takes
                // a name and a caption, which is the whole of what a tab is.
                if (string.Equals(spec.Type, "Tab", StringComparison.OrdinalIgnoreCase))
                {
                    var landed = ApplyTab(designer, spec, survived);

                    if (landed && !survived)
                    {
                        added.Add(spec.Name);
                    }

                    else if (!landed)
                    {
                        notes.Add($"{spec.Name}: no TabStrip named {spec.Parent}, so the tab was not added");
                    }

                    else
                    {
                        setCount++;
                    }

                    continue;
                }

                DispatchObject? target;

                if (!isPage && !survived)
                {
                    var progId =
                        ProgIdFor(spec.Type)
                            ?? spec.Properties.FirstOrDefault(
                                p => string.Equals(p.Path, "ProgId", StringComparison.OrdinalIgnoreCase)
                            )?.Value;

                    if (progId is null)
                    {
                        notes.Add(
                            $"{spec.Name}: '{spec.Type}' is not a toolbox kind and no ProgId line names one, so it was not added"
                        );
                        continue;
                    }

                    DispatchObject? parentObj = null;

                    if (spec.Parent is { Length: > 0 })
                    {
                        if (
                            !activePageKeyByName.TryGetValue(spec.Parent, out var scopedParent)
                            || !controlsByName.TryGetValue(scopedParent, out parentObj)
                        )
                        {
                            controlsByName.TryGetValue(spec.Parent, out parentObj);
                        }
                    }

                    using var owner = spec.Parent is { Length: > 0 }
                        ? (parentObj is not null
                            ? (parentObj.GetDispId("Pages") == DispId.Unknown
                                && parentObj.GetDispId("Controls") != DispId.Unknown
                                ? parentObj.GetObject("Controls")
                                : null)
                            : FindContainerControls(designer, spec.Parent, 0))
                        : designer.GetObject("Controls");

                    if (owner is null)
                    {
                        notes.Add($"{spec.Name}: no container named {spec.Parent}, so it was not added");
                        continue;
                    }

                    var (created, _, _) = AddControlCore(
                        owner,
                        progId,
                        spec.Name,
                        spec.Left,
                        spec.Top,
                        spec.Width,
                        spec.Height
                    );

                    if (controlsByName.Remove(spec.Name, out var previous))
                    {
                        previous.Dispose();
                    }

                    controlsByName[spec.Name] = created;
                    target = created;
                    added.Add(spec.Name);
                }

                else
                {
                    if (!controlsByName.TryGetValue(lookupKey, out target))
                    {
                        target = FindControlNamed(designer, spec.Name, 0);

                        if (target is null)
                        {
                            throw new InvalidOperationException($"no control named {spec.Name}");
                        }

                        controlsByName[lookupKey] = target;
                    }

                    if (spec.Left is { } left)
                    {
                        SetPropertyOnTarget(
                            component,
                            designer,
                            target,
                            "Left",
                            FormatNumber(left),
                            "number",
                            readBack: false
                        );
                        setCount++;
                    }

                    if (spec.Top is { } top)
                    {
                        SetPropertyOnTarget(
                            component,
                            designer,
                            target,
                            "Top",
                            FormatNumber(top),
                            "number",
                            readBack: false
                        );
                        setCount++;
                    }

                    if (spec.Width is { } width)
                    {
                        SetPropertyOnTarget(
                            component,
                            designer,
                            target,
                            "Width",
                            FormatNumber(width),
                            "number",
                            readBack: false
                        );
                        setCount++;
                    }

                    if (spec.Height is { } height)
                    {
                        SetPropertyOnTarget(
                            component,
                            designer,
                            target,
                            "Height",
                            FormatNumber(height),
                            "number",
                            readBack: false
                        );
                        setCount++;
                    }
                }

                if (spec.Caption is { } caption)
                {
                    SetPropertyOnTarget(component, designer, target, "Caption", caption, "text", readBack: false);
                    setCount++;
                }

                foreach (var property in spec.Properties)
                {
                    if (string.Equals(property.Path, "ProgId", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    SetPropertyOnTarget(
                        component,
                        designer,
                        target,
                        property.Path,
                        property.Value,
                        null,
                        readBack: false
                    );
                    setCount++;
                }
            }

            Log.Info($"designer: markup applied to {module}: +{added.Count} -{removed.Count} set {setCount}");
            outcome = new ApplyOutcome(true, [.. added], [.. removed], setCount, null, [.. notes], false);
        }

        catch (Exception ex)
        {
            // The MESSAGE too, not just the type name. "InvalidOperationException" on its own sent
            // three separate investigations looking for a COM refusal that was never there
            // (2026-08-17): what it actually says is which property, and which control.
            Log.Warn($"designer: apply to {module} stopped partway " + $"({ex.GetType().Name}: {ex.Message.Trim()})");
            outcome = new ApplyOutcome(
                false,
                [.. added],
                [.. removed],
                setCount,
                $"stopped at: {ex.Message.Trim()}. What is listed here landed before the refusal.",
                [.. notes],
                false
            );
        }

        finally
        {
            foreach (var held in controlsByName.Values)
            {
                held.Dispose();
            }

            controlsByName.Clear();
            designer?.Dispose();

            if (added.Count > 0 || removed.Count > 0 || setCount > 0)
            {
                InvalidateControlMembers(module);
            }

            KeepDesignerDown(component);
        }

        return outcome;
    }

    /// <summary>Parents compare with the form's own name standing for "no parent", so a
    /// top-level control matches whether its row spells the form or nothing.</summary>
    private static bool SameParent(ControlSpec left, ControlSpec right, string module)
    {
        var leftParent = left.Parent ?? module;
        var rightParent = right.Parent ?? module;
        return string.Equals(leftParent, rightParent, StringComparison.OrdinalIgnoreCase);
    }

    internal static string FormatNumber(double value) =>
        value.ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>
    /// Writes one property of a control, or of the form itself when no control is named, and
    /// answers what the property READS BACK - the Properties panel's convention, because a
    /// write proving only that it was asked for is a lie. One level of dotting reaches an
    /// object-valued property's member (Font.Size); a form property the designer does not
    /// carry - Width, Height - falls through to the component's Properties collection, which
    /// is what the native Properties window writes. Throws rather than answering, because
    /// both its callers - the route and the apply - turn refusals into their own shapes.
    /// </summary>
    internal static string SetControlProperty(
        DispatchObject component,
        DispatchObject designer,
        string? name,
        string property,
        string value,
        string? asKind
    )
    {
        using var found = name is { Length: > 0 } ? FindControlNamed(designer, name, 0) : null;

        if (name is { Length: > 0 } && found is null)
        {
            throw new InvalidOperationException($"no control named {name}");
        }

        return SetPropertyOnTarget(component, designer, found, property, value, asKind, readBack: true);
    }

    private static string SetPropertyOnTarget(
        DispatchObject component,
        DispatchObject designer,
        DispatchObject? found,
        string property,
        string value,
        string? asKind,
        bool readBack
    )
    {
        var target = found ?? designer;

        var head = property;
        string? tail = null;
        var dot = property.IndexOf('.');

        if (dot > 0 && dot < property.Length - 1)
        {
            head = property[..dot];
            tail = property[(dot + 1)..];
        }

        // A PICTURE never goes through the property bag, whatever it belongs to. The bag hands
        // out a VBE `Property` wrapper whose own `Value` takes a variant, and a picture assigned
        // through one is a value copy of an interface pointer rather than the reference put the
        // control wants. The designer answers the picture the canvas paints, so it is also the
        // slot the write belongs in.
        if (tail is null && IsPictureSlot(property))
        {
            WriteDesignerProperty(target, property, value, asKind);

            if (!readBack)
            {
                return string.Empty;
            }

            using var written = PictureBytes.PictureOn(target, property);
            return PictureBytes.Describe(written);
        }

        if (tail is null && found is null)
        {
            // THE BAG FIRST for a form-level property, the designer dispatch only when the
            // bag lacks the name. Wrap Item() lookup because Properties.Item throws DISP_E_BADINDEX
            // for designer-only properties (such as KeepScrollBarsVisible, Cycle, DrawBuffer, Zoom).
            using var properties = component.GetObject("Properties");
            DispatchObject? row = null;

            if (properties is not null)
            {
                try
                {
                    row = properties.CallObject("Item", property);
                }

                catch
                {
                    row = null;
                }
            }

            if (row is not null)
            {
                using (row)
                {
                    // Pass (designer, property) as the type-library metadata source so enum names
                    // and colours resolve against the UserForm property rather than VBIDE.Property.Value.
                    WriteDesignerProperty(row, "Value", value, asKind, designer, property);

                    if (!readBack)
                    {
                        return string.Empty;
                    }

                    var (_, rowDisplay) = row.ReadProperty("Value");
                    return rowDisplay;
                }
            }

            if (target.GetDispId(property) == DispId.Unknown)
            {
                throw new InvalidOperationException($"no property named {property}, on the component or the designer");
            }
        }

        if (tail is null)
        {
            WriteDesignerProperty(target, property, value, asKind);

            if (!readBack)
            {
                return string.Empty;
            }

            var (_, display) = target.ReadProperty(property);
            return display;
        }

        using var inner = target.GetObject(head);

        if (inner is null)
        {
            throw new InvalidOperationException($"{head} is not an object, so {property} cannot be reached");
        }

        WriteDesignerProperty(inner, tail, value, asKind);

        if (!readBack)
        {
            return string.Empty;
        }

        var (_, innerDisplay) = inner.ReadProperty(tail);
        return innerDisplay;
    }

    /// <summary>
    /// Writes with the type the value spells, unless the caller names one with `as`. The
    /// heuristic order matters: "True" is a flag before it is text, "12" is a whole number
    /// before it is a double, and anything else is text - a caption of "123" wants as=text,
    /// which is why the override exists.
    /// </summary>
    /// <summary>
    /// The kind a write should use when the caller did not name one: the property's OWN current
    /// variant, which is the only source that cannot be wrong. A numeric property handed
    /// something that is not a number is being given a colour by name or by hash, which is the
    /// one spelling the document uses for a value the model stores as an integer.
    /// </summary>
    /// <summary>
    /// What the type library says about the properties of whatever is being written to, shared
    /// and cached by class name. The panel has its own for its own reasons; the APPLY needs one
    /// too, because a document may spell an enum by the member's name and only the library can
    /// turn that back into the number the model stores.
    /// </summary>
    private static readonly PropertyTypes Library = new();

    /// <summary>
    /// WHAT MSFORMS' OWN AutoSize WOULD MAKE A CONTROL, measured and put straight back.
    ///
    /// "Size to Fit" cannot be computed on the page and the measurements are why (2026-08-18).
    /// A page-side read of the caption's ink agrees with the runtime for a Label - 35 against
    /// 35.25 - and is wrong for everything else it was tried on:
    ///
    ///     Label NameLabel      page 35x10    AutoSize 35.25x9.75
    ///     CheckBox Taxable     page 39x10    AutoSize 48.75x17.25
    ///     ToggleButton Hold    page 18x11    AutoSize 28.5x21.75
    ///     CommandButton Ok     page 72x24    AutoSize 220.5x198.1
    ///
    /// The glyph and gap of a check box, the chrome a button draws round its caption, and above
    /// all a PICTURE - the OK button sizes to a 256-square logo at natural size, which the canvas
    /// draws scaled down and therefore cannot measure. A table of per-kind allowances written
    /// down here would be a guess that reads right on one machine and one font.
    ///
    /// So the gesture asks the authority. AutoSize is set, the box read, and BOTH put back - the
    /// flag and the geometry - so the form is exactly as it was found, and the page writes the
    /// measured size into the DOCUMENT where every other gesture writes. The form is touched to
    /// measure and not to change, which is the narrowest thing that can answer this honestly.
    ///
    /// Product-side rather than in the debug half, because the canvas gesture ships in Release
    /// and the debug route is the second caller, not the first.
    /// </summary>
    internal static (double? Width, double? Height, string? Complaint) MeasureAutoSize(
        DispatchObject component,
        string module,
        string control
    )
    {
        if (IsDesignerAccessBlocked(component))
        {
            return (null, null, "Cannot apply form changes while the project or a UserForm is running.");
        }

        DispatchObject? designer = null;

        try
        {
            designer = OpenDesigner(component);

            if (designer is null)
            {
                return (null, null, $"{module} has no designer to measure");
            }

            using var found = FindControlNamed(designer, control, 0);

            if (found is null)
            {
                return (null, null, $"{module} has no control named {control}");
            }

            var wasWidth = TryNumber(found, "Width");
            var wasHeight = TryNumber(found, "Height");
            var wasAuto = TryFlag(found, "AutoSize");

            if (wasAuto is null)
            {
                return (null, null, $"{control} has no AutoSize, so it has no natural size to fit to");
            }

            double? width = null;
            double? height = null;

            try
            {
                found.SetBool("AutoSize", true);
                width = TryNumber(found, "Width");
                height = TryNumber(found, "Height");
            }

            catch (Exception ex)
            {
                Log.Info($"designer: {control} would not autosize ({ex.GetType().Name}: {ex.Message.Trim()})");
            }

            finally
            {
                // PUT BACK IN THE OPPOSITE ORDER IT WAS TAKEN, and unconditionally: AutoSize first,
                // because while it is on the control refuses a size, and the geometry after it. A
                // measurement that leaves the form changed is not a measurement.
                try
                {
                    found.SetBool("AutoSize", wasAuto.Value);
                }

                catch
                { /* nothing left to undo */ }

                if (wasWidth is { } backWidth)
                {
                    try
                    {
                        found.SetDouble("Width", backWidth);
                    }

                    catch { }
                }

                if (wasHeight is { } backHeight)
                {
                    try
                    {
                        found.SetDouble("Height", backHeight);
                    }

                    catch { }
                }
            }

            return width is null || height is null
                ? (null, null, $"{control} did not answer a size with AutoSize on")
                : (width, height, null);
        }

        finally
        {
            designer?.Dispose();

            try
            {
                KeepDesignerDown(component);
            }

            catch
            { /* best-effort teardown */ }
        }
    }

    private static string InferKind(
        DispatchObject target,
        string property,
        string value,
        DispatchObject? metadataTarget = null,
        string? metadataProperty = null
    )
    {
        System.Runtime.InteropServices.VarEnum variant;

        try
        {
            (variant, _) = target.ReadProperty(property);
        }

        catch
        {
            // A property that will not answer takes the value as text, which is what the dialect
            // did before anything could ask.
            return "text";
        }

        if (variant == System.Runtime.InteropServices.VarEnum.VT_BSTR)
        {
            return "text";
        }

        if (variant == System.Runtime.InteropServices.VarEnum.VT_BOOL)
        {
            return "flag";
        }

        if (
            variant is System.Runtime.InteropServices.VarEnum.VT_NULL
                or System.Runtime.InteropServices.VarEnum.VT_EMPTY
        )
        {
            if (bool.TryParse(value, out _))
            {
                return "flag";
            }

            if (
                double.TryParse(
                    value,
                    System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out _
                )
            )
            {
                return "number";
            }

            return "text";
        }

        if (
            double.TryParse(
                value,
                System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.InvariantCulture,
                out _
            )
        )
        {
            return "number";
        }

        /*
         * AN ENUM MEMBER BY NAME, before anything is guessed to be a colour.
         *
         * A numeric property handed a word is one of two things - a colour spelled `#c0c0c0` or
         * `ButtonFace`, or an enum member spelled `fmTextAlignLeft` - and this guessed colour for
         * both. The panel used to hide that: its writes went through the host, which resolved the
         * member against the library first. Since a Properties row on a designer tab writes the
         * DOCUMENT instead (#68), the member name reaches the apply as an attribute, the apply
         * called it a colour, and the whole apply stopped partway on "fmTextAlignLeft is not a
         * colour" - which took F5 over that form down with it, because Run applies first
         * (2026-08-17, #71).
         */
        var metaTarget = metadataTarget ?? target;
        var metaProperty = metadataProperty ?? property;

        if (MemberValueOf(metaTarget, metaProperty, value) is not null)
        {
            return "member";
        }

        try
        {
            if (
                Library
                    .Of(metaTarget)
                    .TryGetValue(metaProperty, out var shape)
                && shape.Colour
            )
            {
                return "colour";
            }
        }

        catch
        {
            // Fall through to colour-spelling check when no type library is available.
        }

        return SystemColours.Unspell(value) is not null ? "colour" : "text";
    }

    /// <summary>The number an enum member's NAME stands for on this property, or null when the
    /// library knows no such member.</summary>
    private static int? MemberValueOf(DispatchObject target, string property, string value)
    {
        try
        {
            if (
                !Library
                    .Of(target)
                    .TryGetValue(property, out var shape)
                || shape.Members is not { Count: > 0 } members
            )
            {
                return null;
            }

            return members.FirstOrDefault(
                member => string.Equals(member.Name, value, StringComparison.OrdinalIgnoreCase)
            )?.Value;
        }

        catch
        {
            // A subject with no readable type library names no members.
            return null;
        }
    }

    private static void WriteDesignerProperty(
        DispatchObject target,
        string property,
        string value,
        string? asKind,
        DispatchObject? metadataTarget = null,
        string? metadataProperty = null
    )
    {
        // A PICTURE takes a file, not a value, and it is the one property in the panel whose
        // written text is not what it ends up holding: the developer chooses `logo.png` and the
        // control holds a picture object. An empty string takes it off, which is the panel's
        // Clear and the api's way of saying Nothing.
        if (IsPictureSlot(property))
        {
            if (value.Trim().Length == 0)
            {
                target.ClearObject(property);
                return;
            }

            // The control's own BackColor goes with it, for what a transparent PNG's holes
            // become: an OLE picture is a bitmap and a bitmap has no alpha, so they become a
            // colour, and the colour that makes them disappear is the one behind them.
            using var picture = PictureBytes.FromPath(value.Trim(), TryInt(target, "BackColor"));
            target.SetObject(property, picture);
            return;
        }

        // WHAT THE PROPERTY ITSELF SAYS IT IS, when the caller does not say. A document cannot be
        // trusted to carry the type - every attribute in the tagged dialect is quoted, so `12`
        // and `"12"` look alike - and it does not have to: reading the property's CURRENT value
        // gives its variant, which is the type the write has to match. This also makes a
        // hand-typed document that spells a colour `#c0c0c0` land as the number MSForms stores.
        var metaTarget = metadataTarget ?? target;
        var metaProperty = metadataProperty ?? property;
        var kind = asKind;

        if (string.IsNullOrEmpty(kind))
        {
            kind = InferKind(target, property, value, metaTarget, metaProperty);
        }

        switch (kind)
        {
            case "text":
                target.SetString(property, value);
                return;

            case "flag":
                target.SetBool(property, bool.Parse(value));
                return;

            case "member":
                target.SetInt32(
                    property,
                    MemberValueOf(metaTarget, metaProperty, value)
                        ?? throw new InvalidOperationException($"{value} is not a member of {metaProperty}")
                );
                return;

            case "colour":
                target.SetInt32(
                    property,
                    SystemColours.Unspell(value) ?? throw new InvalidOperationException($"{value} is not a color")
                );
                return;

            case "number":
                if (
                    int.TryParse(
                        value,
                        System.Globalization.NumberStyles.Integer,
                        System.Globalization.CultureInfo.InvariantCulture,
                        out var asked
                    )
                )
                {
                    target.SetInt32(property, asked);
                }

                else
                {
                    target.SetDouble(
                        property,
                        double.Parse(
                            value,
                            System.Globalization.NumberStyles.Float,
                            System.Globalization.CultureInfo.InvariantCulture
                        )
                    );
                }

                return;
        }

        if (bool.TryParse(value, out var flag))
        {
            target.SetBool(property, flag);
        }

        else if (
            int.TryParse(
                value,
                System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture,
                out var whole
            )
        )
        {
            target.SetInt32(property, whole);
        }

        else if (
            double.TryParse(
                value,
                System.Globalization.NumberStyles.Float,
                System.Globalization.CultureInfo.InvariantCulture,
                out var real
            )
        )
        {
            target.SetDouble(property, real);
        }

        else
        {
            target.SetString(property, value);
        }
    }

    /// <summary>
    /// The SENTENCE AFTER THE REFUSAL, for the two failures a developer can do something about.
    ///
    /// Measured 2026-08-16, adding a dozen real third-party ProgIDs to the fixture form. Every
    /// one of them came back with one of two messages and neither says what to do:
    ///
    ///   - `Invalid class string` - the control is not registered on this machine at all. The
    ///     ProgID is a spelling, and a spelling nothing answers to is a typo or a missing OCX.
    ///   - `The subject is not trusted for the specified action` - TRUST_E_SUBJECT_NOT_TRUSTED,
    ///     and the control IS registered: `MSComctlLib.TreeCtrl.2`, `Shell.Explorer.2` and
    ///     `RefEdit.Ctrl` all resolve on this machine and all are refused. That is OFFICE
    ///     refusing, not MSForms and not this product - the Trust Center's ActiveX setting turns
    ///     every non-MSForms control off, and nothing in a form can create one while it is on.
    ///
    /// Naming the second one matters more than it looks. Without it the refusal reads as a defect
    /// in xlide, and the developer's next hour goes into the wrong place entirely.
    /// </summary>
    private static string WhyAddFailed(Exception ex, string? name)
    {
        const int SubjectNotTrusted = unchecked((int)0x800B0004);

        if (ex.HResult == SubjectNotTrusted || ex.Message.Contains("not trusted", StringComparison.OrdinalIgnoreCase))
        {
            return " - Office is refusing to create ActiveX controls at all, which is the Trust"
                + " Center's ActiveX Settings rather than anything about this control";
        }

        if (ex.Message.Contains("Invalid class string", StringComparison.OrdinalIgnoreCase))
        {
            return " - no control of that ProgID is registered on this machine";
        }

        // MSForms answers `error 800a9c6c` and nothing else for a NAME it will not take, which
        // teaches a developer nothing at all (measured 2026-08-16, adding a control called
        // `_Leading`). A control's name is a VBA identifier, and the rule is worth stating.
        // The same rule the markup's lint squiggles with, from the same place: one answer to
        // "is this a name MSForms will take", whichever end of the product asks.
        return name is { Length: > 0 } && !FormMarkup.IsIdentifier(name)
            ? $" - '{name}' is not a name MSForms will take: a control's name is a VBA identifier,"
                + " so it starts with a letter and holds only letters, digits and underscores"
            : string.Empty;
    }

    /// <summary>
    /// The add itself, against a resolved Controls collection: the control asked for, placed -
    /// or nothing, because an add that cannot then take its geometry is taken back out. Throws
    /// rather than answering, for the same reason the property write does.
    /// </summary>
    internal static (string Name, string Type) AddControl(
        DispatchObject owner,
        string progId,
        string? name,
        double? left,
        double? top,
        double? width,
        double? height
    )
    {
        var (added, actualName, friendly) = AddControlCore(owner, progId, name, left, top, width, height);
        added.Dispose();
        return (actualName, friendly);
    }

    private static (DispatchObject Control, string Name, string Type) AddControlCore(
        DispatchObject owner,
        string progId,
        string? name,
        double? left,
        double? top,
        double? width,
        double? height
    )
    {
        DispatchObject? added;

        try
        {
            added = name is { Length: > 0 } ? owner.CallObject("Add", progId, name) : owner.CallObject("Add", progId);
        }

        catch (Exception ex)
        {
            throw new InvalidOperationException(
                $"the designer refused to add a {progId} ({ex.Message.Trim()}){WhyAddFailed(ex, name)}"
            );
        }

        if (added is null)
        {
            throw new InvalidOperationException($"the designer answered nothing for a {progId}");
        }

        var handedOff = false;

        try
        {
            var actualName = TryText(added, "Name") ?? name ?? "";

            try
            {
                if (left is { } l)
                {
                    added.SetDouble("Left", l);
                }

                if (top is { } t)
                {
                    added.SetDouble("Top", t);
                }

                if (width is { } w)
                {
                    added.SetDouble("Width", w);
                }

                if (height is { } h)
                {
                    added.SetDouble("Height", h);
                }
            }

            catch (Exception ex)
            {
                try
                {
                    owner.Invoke("Remove", actualName);
                }

                catch (Exception undo)
                {
                    Log.Warn($"designer: could not undo the add ({undo.GetType().Name})");
                }

                throw new InvalidOperationException(
                    $"'{actualName}' would not take its geometry, so nothing was added ({ex.Message.Trim()})"
                );
            }

            var friendly = FriendlyType(added.TypeName() ?? progId);
            handedOff = true;
            return (added, actualName, friendly);
        }

        finally
        {
            if (!handedOff)
            {
                added.Dispose();
            }
        }
    }

    /// <summary>Collects every control and MultiPage page in one pass for O(1) lookup during ApplyMarkup.</summary>
    private static void CollectControlsByName(
        DispatchObject container,
        Dictionary<string, DispatchObject> map,
        int depth
    )
    {
        if (depth > 8)
        {
            return;
        }

        using var controls = container.GetObject("Controls");

        if (controls is null)
        {
            return;
        }

        foreach (var control in ItemsOf(controls))
        {
            var kept = false;

            try
            {
                var name = TryText(control, "Name");

                if (name is { Length: > 0 } && !map.ContainsKey(name))
                {
                    map[name] = control;
                    kept = true;
                }

                if (control.GetDispId("Pages") != DispId.Unknown)
                {
                    using var pages = control.GetObject("Pages");

                    if (pages is not null)
                    {
                        foreach (var page in ItemsOf(pages))
                        {
                            var keptPage = false;

                            try
                            {
                                var pageName = TryText(page, "Name");
                                var pageKey = pageName is { Length: > 0 }
                                    ? (name is { Length: > 0 } ? $"{name}\0{pageName}" : pageName)
                                    : null;

                                if (pageKey is not null && !map.ContainsKey(pageKey))
                                {
                                    map[pageKey] = page;
                                    keptPage = true;
                                }

                                CollectControlsByName(page, map, depth + 1);
                            }

                            finally
                            {
                                if (!keptPage)
                                {
                                    page.Dispose();
                                }
                            }
                        }
                    }
                }

                else if (control.GetDispId("Controls") != DispId.Unknown)
                {
                    CollectControlsByName(control, map, depth + 1);
                }
            }

            finally
            {
                if (!kept)
                {
                    control.Dispose();
                }
            }
        }
    }

    /// <summary>
    /// The remove itself: through the collection that owns the control. False when no control
    /// carries the name - which for the markup diff is an answer, not a failure, because a
    /// child leaves with its removed container.
    /// </summary>
    internal static bool RemoveControl(DispatchObject designer, string name)
    {
        using var owner = FindOwnerControls(designer, name, 0);

        if (owner is null)
        {
            return false;
        }

        try
        {
            owner.Invoke("Remove", name);
        }

        catch (Exception ex)
        {
            throw new InvalidOperationException($"the designer refused to remove {name} ({ex.Message.Trim()})");
        }

        return true;
    }

    /// <summary>A TabStrip's Tabs collection, by the strip's name. Null when the name is not a
    /// strip, which is how a Tab line under the wrong parent becomes a note rather than a
    /// failure.</summary>
    private static DispatchObject? TabsOf(DispatchObject designer, string? stripName)
    {
        if (stripName is not { Length: > 0 })
        {
            return null;
        }

        using var strip = FindControlNamed(designer, stripName, 0);
        return strip is not null && strip.GetDispId("Tabs") != DispId.Unknown ? strip.GetObject("Tabs") : null;
    }

    /// <summary>
    /// A tab the document names: made if the strip has no such tab, and its caption written
    /// either way. Answers false only when there is no strip of that name to work on.
    /// </summary>
    private static bool ApplyTab(DispatchObject designer, ControlSpec spec, bool survived)
    {
        using var tabs = TabsOf(designer, spec.Parent);

        if (tabs is null)
        {
            return false;
        }

        if (!survived)
        {
            // The NAME alone: MSForms takes a caption too, but the caption line below sets it
            // anyway and a tab created with only its name is captioned with it, which is the
            // same default the native New Page gives.
            tabs.Invoke("Add", spec.Name);
        }

        if (spec.Caption is { } caption)
        {
            using var tab = TabNamed(tabs, spec.Name);
            tab?.SetString("Caption", caption);
        }

        return true;
    }

    /// <summary>Takes a tab out of its strip, by name.</summary>
    private static bool RemoveTab(DispatchObject designer, string? stripName, string name)
    {
        using var tabs = TabsOf(designer, stripName);

        if (tabs is null)
        {
            return false;
        }

        try
        {
            tabs.Invoke("Remove", name);
            return true;
        }

        catch (Exception ex)
        {
            throw new InvalidOperationException($"the strip refused to remove {name} ({ex.Message.Trim()})");
        }
    }

    /// <summary>One tab of a strip, by name - the collection indexes by name as well as by
    /// number, but a walk is the honest way to answer "is there one".</summary>
    private static DispatchObject? TabNamed(DispatchObject tabs, string name)
    {
        if (TryInt(tabs, "Count") is not { } count)
        {
            return null;
        }

        for (var index = 0; index < count; index++)
        {
            var tab = tabs.GetItem(index);

            if (tab is not null && string.Equals(TryText(tab, "Name"), name, StringComparison.OrdinalIgnoreCase))
            {
                return tab;
            }

            tab?.Dispose();
        }

        return null;
    }

    /// <summary>
    /// Brings a control to the front of its container or sends it to the back - MSForms' own
    /// ZOrder, which is a METHOD rather than a property and so is reachable through none of the
    /// property paths this service otherwise uses.
    /// </summary>
    internal static bool ZOrderControl(DispatchObject designer, string name, bool toFront)
    {
        using var control = FindControlNamed(designer, name, 0);

        if (control is null)
        {
            return false;
        }

        try
        {
            // fmZOrderFront is 0 and fmZOrderBack is 1, which is the one place in this file where
            // a bare number is the API rather than a value we chose.
            control.Invoke("ZOrder", toFront ? 0 : 1);
        }

        catch (Exception ex)
        {
            throw new InvalidOperationException($"the designer refused to reorder {name} ({ex.Message.Trim()})");
        }

        return true;
    }

    /// <summary>A container's Controls collection by the container's name: a Frame's, or a
    /// MultiPage PAGE's, searched recursively - a MultiPage itself takes controls on its
    /// pages, never directly.</summary>
    internal static DispatchObject? FindContainerControls(DispatchObject container, string wanted, int depth)
    {
        if (depth > 8)
        {
            return null;
        }

        using var controls = container.GetObject("Controls");

        if (controls is null)
        {
            return null;
        }

        foreach (var control in ItemsOf(controls))
        {
            using (control)
            {
                var name = TryText(control, "Name");

                if (control.GetDispId("Pages") != DispId.Unknown)
                {
                    using var pages = control.GetObject("Pages");

                    if (pages is not null)
                    {
                        foreach (var page in ItemsOf(pages))
                        {
                            using (page)
                            {
                                if (string.Equals(TryText(page, "Name"), wanted, StringComparison.OrdinalIgnoreCase))
                                {
                                    return page.GetObject("Controls");
                                }

                                var below = FindContainerControls(page, wanted, depth + 1);

                                if (below is not null)
                                {
                                    return below;
                                }
                            }
                        }
                    }
                }

                else if (control.GetDispId("Controls") != DispId.Unknown)
                {
                    if (string.Equals(name, wanted, StringComparison.OrdinalIgnoreCase))
                    {
                        return control.GetObject("Controls");
                    }

                    var below = FindContainerControls(control, wanted, depth + 1);

                    if (below is not null)
                    {
                        return below;
                    }
                }
            }
        }

        return null;
    }

    /// <summary>
    /// The collection that owns the named control. Containers are searched BEFORE this level's
    /// names, so a flat top-level collection cannot claim a control its Frame owns.
    /// </summary>
    private static DispatchObject? FindOwnerControls(DispatchObject container, string wanted, int depth)
    {
        if (depth > 8)
        {
            return null;
        }

        var controls = container.GetObject("Controls");

        if (controls is null)
        {
            return null;
        }

        var keep = false;

        try
        {
            var foundHere = false;

            foreach (var control in ItemsOf(controls))
            {
                using (control)
                {
                    if (
                        !foundHere
                        && string.Equals(TryText(control, "Name"), wanted, StringComparison.OrdinalIgnoreCase)
                    )
                    {
                        foundHere = true;
                    }

                    if (control.GetDispId("Pages") != DispId.Unknown)
                    {
                        using var pages = control.GetObject("Pages");

                        if (pages is null)
                        {
                            continue;
                        }

                        foreach (var page in ItemsOf(pages))
                        {
                            using (page)
                            {
                                var below = FindOwnerControls(page, wanted, depth + 1);

                                if (below is not null)
                                {
                                    return below;
                                }
                            }
                        }
                    }

                    else if (control.GetDispId("Controls") != DispId.Unknown)
                    {
                        var below = FindOwnerControls(control, wanted, depth + 1);

                        if (below is not null)
                        {
                            return below;
                        }
                    }
                }
            }

            if (foundHere)
            {
                keep = true;
                return controls;
            }
        }

        finally
        {
            if (!keep)
            {
                controls.Dispose();
            }
        }

        return null;
    }

    /// <summary>
    /// The named control itself, wherever it sits - or a Page by its name, since pages take
    /// property writes too. Match order does not matter: form-wide names are unique.
    /// </summary>
    internal static DispatchObject? FindControlNamed(DispatchObject container, string wanted, int depth)
    {
        if (depth > 8)
        {
            return null;
        }

        using var controls = container.GetObject("Controls");

        if (controls is null)
        {
            return null;
        }

        foreach (var control in ItemsOf(controls))
        {
            var give = true;

            try
            {
                if (string.Equals(TryText(control, "Name"), wanted, StringComparison.OrdinalIgnoreCase))
                {
                    give = false;
                    return control;
                }

                if (control.GetDispId("Pages") != DispId.Unknown)
                {
                    using var pages = control.GetObject("Pages");

                    if (pages is null)
                    {
                        continue;
                    }

                    foreach (var page in ItemsOf(pages))
                    {
                        var keepPage = false;

                        try
                        {
                            if (string.Equals(TryText(page, "Name"), wanted, StringComparison.OrdinalIgnoreCase))
                            {
                                keepPage = true;
                                return page;
                            }

                            var below = FindControlNamed(page, wanted, depth + 1);

                            if (below is not null)
                            {
                                return below;
                            }
                        }

                        finally
                        {
                            if (!keepPage)
                            {
                                page.Dispose();
                            }
                        }
                    }
                }

                else if (control.GetDispId("Controls") != DispId.Unknown)
                {
                    var below = FindControlNamed(control, wanted, depth + 1);

                    if (below is not null)
                    {
                        return below;
                    }
                }
            }

            finally
            {
                if (give)
                {
                    control.Dispose();
                }
            }
        }

        return null;
    }

    /// <summary>
    /// The standard toolbox: the everyday name a document spells, and the coclass an apply creates
    /// for it. ONE list - `ProgIdFor` answers from it, the defaults inventory measures each entry,
    /// and the language service offers exactly these kinds - so a kind a document can be given is
    /// a kind a completion can suggest, by construction rather than by two lists agreeing.
    /// </summary>
    internal static readonly IReadOnlyDictionary<string, string> Toolbox = new Dictionary<string, string>(
        StringComparer.OrdinalIgnoreCase
    )
    {
        ["Label"] = "Forms.Label.1",
        ["TextBox"] = "Forms.TextBox.1",
        ["ComboBox"] = "Forms.ComboBox.1",
        ["ListBox"] = "Forms.ListBox.1",
        ["CheckBox"] = "Forms.CheckBox.1",
        ["OptionButton"] = "Forms.OptionButton.1",
        ["ToggleButton"] = "Forms.ToggleButton.1",
        ["Frame"] = "Forms.Frame.1",
        ["CommandButton"] = "Forms.CommandButton.1",
        ["TabStrip"] = "Forms.TabStrip.1",
        ["MultiPage"] = "Forms.MultiPage.1",
        ["ScrollBar"] = "Forms.ScrollBar.1",
        ["SpinButton"] = "Forms.SpinButton.1",
        ["Image"] = "Forms.Image.1"
    };

    /// <summary>The standard toolbox by its everyday names, or any ProgID a caller spells whole.</summary>
    internal static string? ProgIdFor(string type) =>
        type.Contains('.') ? type : Toolbox.TryGetValue(type, out var progId) ? progId : null;
}
