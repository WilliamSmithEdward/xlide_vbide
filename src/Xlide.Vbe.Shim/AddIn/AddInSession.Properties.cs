using System.Runtime.InteropServices;
using System.Runtime.InteropServices.Marshalling;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Sync;

namespace Xlide.Vbe.Shim.AddIn;

internal sealed partial class AddInSession
{
    /// <summary>
    /// The component whose properties the panel shows: the explorer's selection, or the shown
    /// module when nothing has been selected.
    /// </summary>
    private string? _propertiesTarget;

    /// <summary>
    /// The project <see cref="_propertiesTarget"/> belongs to, by identity. Two workbooks each
    /// hold a ThisWorkbook and a Sheet1, and a target held by name alone was looked up in
    /// whichever project answered first: the panel showed, and edited, the other workbook's
    /// sheet. Null when the selection came without one, which falls back to the shown project.
    /// </summary>
    private string? _propertiesProject;

    /// <summary>
    /// The component the panel is aimed at, in the project it was selected in. Anywhere at all
    /// only when that project no longer holds it, which is what the lookup did before.
    /// </summary>
    private DispatchObject? FindPropertiesComponent(
        string component,
        out string? foundProject,
        string? targetOverride = null,
        string? projectOverride = null
    )
    {
        var effectiveTarget = targetOverride ?? _propertiesTarget;
        var effectiveProject = projectOverride ?? _propertiesProject;
        var owner = effectiveTarget is null ? _shownProject : effectiveProject ?? _shownProject;

        if (owner is not null)
        {
            return FindComponent(component, owner, out foundProject);
        }

        return FindComponent(component, null, out foundProject);
    }

    /// <summary>Component types, as the editor numbers them.</summary>
    private const int DocumentComponent = 100;

    /// <summary>
    /// The control the Properties panel is aimed at, on the form `_propertiesTarget` names -
    /// the canvas selection's half of M4. Null means the panel shows the component itself,
    /// which is everything that existed before controls could be selected. Cleared wherever
    /// the target moves to another component.
    /// </summary>
    private string? _propertiesControl;

    /// <summary>
    /// What the panel's numbers MEAN, read from each object's type library once per class: enum
    /// members by name, colours as the hex the VBE spells. Lives for the session because a
    /// loaded type does not change, and the panel republishes on every selection.
    /// </summary>
    private readonly PropertyTypes _propertyTypes = new();

    /// <summary>
    /// What each control KIND holds untouched, measured once per kind from a bare instance of
    /// its coclass, and what each of those properties means. The inventory the markup projection
    /// will compare against to print only what a developer changed, and the vocabulary the markup
    /// tab's completions and hovers answer from; readable through `defaults?type=` and
    /// `vocabulary`, which is how the claims get checked before anything depends on them.
    /// </summary>
    private readonly ControlDefaults _controlDefaults;

    /// <summary>
    /// The markup language's vocabulary, sent to the page for its completions and hovers. Measured
    /// from coclasses and type libraries, so the only per-form part is the Form entry itself - the
    /// module names the live form that describes it.
    /// </summary>
    private void PublishFormMarkupVocabulary(string module, string? projectDisplay)
    {
        try
        {
            using var component = IsDesignerAccessBlocked()
                ? null
                : FindComponent(module, ProjectIdFromDisplay(projectDisplay) ?? _shownProject, out _);
            _editorSurface?.PublishFormMarkupVocabulary(
                FormMarkupVocabulary.Of(_controlDefaults, _propertyTypes, component)
            );
        }

        catch (Exception ex)
        {
            // A vocabulary that cannot be read leaves the tab's completions empty, which is the
            // surface this product had yesterday - not a reason to take the tab down.
            Log.Info($"markup vocabulary: {module} could not be described ({ex.GetType().Name}: {ex.Message.Trim()})");
        }
    }

    private bool _deferredPublishProperties;
    private string? _lastShownPropertiesKey;

    private static string ComponentKindLabel(int componentType) => componentType switch
    {
        1 => "Module",
        2 => "Class Module",
        3 => "UserForm",
        11 => "ActiveX Designer",
        DocumentComponent => "Document",
        _ => "Component"
    };

    private void ShowPropertiesSnapshot(
        EditorSurface surface,
        string propertiesKey,
        string component,
        string kind,
        SurfacePropertyEntry[] entries
    )
    {
        _lastShownPropertiesKey = propertiesKey;
        surface.ShowProperties(component, kind, entries);
    }

    private void FlushDeferredProperties()
    {
        if (!_deferredPublishProperties || IsDesignerAccessBlocked())
        {
            return;
        }

        _deferredPublishProperties = false;
        PublishProperties();
    }

    private void PublishProperties()
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        using var activityScope = HostActivity.Enter("publishProperties");

        var target = _propertiesTarget ?? surface.Module;

        if (target is null)
        {
            ShowNoProperties();
            return;
        }

        if (_propertiesControl is { Length: > 0 } selectedControl)
        {
            PublishControlProperties(target, selectedControl);
            return;
        }

        var fallbackKind = "Component";
        var targetKey = $"{_propertiesProject ?? _shownProject ?? string.Empty}\0{target}";

        try
        {
            using var found = FindPropertiesComponent(target, out var foundIn);

            if (found is null)
            {
                // The component the panel is aimed at is not there any more. Republishing is what
                // a removal does; noticing that the target went with it is THIS method's job,
                // because the alternative is every removal path remembering to clear the aim and
                // one of them forgetting - which is what happened, and the panel went on
                // describing a form the tree no longer listed (reported 2026-08-15).
                if (ForgetMissingTarget(target, surface))
                {
                    PublishProperties();
                }

                return;
            }

            targetKey = $"{foundIn ?? _propertiesProject ?? _shownProject ?? string.Empty}\0{target}";
            var componentType = found.GetInt32("Type");
            fallbackKind = ComponentKindLabel(componentType);

            if (componentType is 3 or 11 && IsDesignerAccessBlocked())
            {
                _deferredPublishProperties = true;
                UpdatePolling();

                if (!string.Equals(_lastShownPropertiesKey, targetKey, StringComparison.OrdinalIgnoreCase))
                {
                    ShowPropertiesSnapshot(
                        surface,
                        targetKey,
                        target,
                        fallbackKind,
                        [new SurfacePropertyEntry("(Name)", target, true, false)]
                    );
                }

                return;
            }

            // What the values MEAN, from the type library of the thing that owns them - and what
            // the library says is not the developer's business, which is how the panel knows to
            // leave a row out rather than draw it as "[object]". For UserForms, opening the
            // designer first through TypeSourceOf also materialises unloaded .xlsb form property
            // collections that otherwise answer Count = 0 or E_FAIL (#632).
            var typed = TypeSourceOf(found, target, foundIn);

            try
            {
                using var properties = found.GetObject("Properties");

                if (properties is null)
                {
                    if (!string.Equals(_lastShownPropertiesKey, targetKey, StringComparison.OrdinalIgnoreCase))
                    {
                        ShowPropertiesSnapshot(
                            surface,
                            targetKey,
                            target,
                            fallbackKind,
                            [new SurfacePropertyEntry("(Name)", target, true, false)]
                        );
                    }

                    return;
                }

                var count = properties.GetInt32("Count");
                var described = typed is null ? null : _propertyTypes.Describe(typed);

                // Names first, values second. Enumerating names runs nothing; it is the value reads
                // that must be limited to what is known to be safe. For non-document components we keep
                // the already-fetched Property wrappers so the second pass does not re-fetch by name.
                var names = new List<string>(count);
                // prettycsharp-ignore
                var keptProperties = componentType != DocumentComponent
                    ? new List<(string Name, DispatchObject Property)>(count)
                    : null;

                try
                {
                    for (var i = 1; i <= count; i++)
                    {
                        var property = properties.GetItem(i);

                        if (property is null)
                        {
                            continue;
                        }

                        var retained = false;

                        try
                        {
                            if (property.GetString("Name") is { Length: > 0 } name)
                            {
                                names.Add(name);

                                if (keptProperties is not null)
                                {
                                    keptProperties.Add((name, property));
                                    retained = true;
                                }
                            }
                        }

                        catch (Exception)
                        {
                            // A property that will not even say its name has nothing to offer the panel.
                        }

                        finally
                        {
                            if (!retained)
                            {
                                property.Dispose();
                            }
                        }
                    }

                    string kind;
                    HashSet<string>? allowed;

                    if (componentType == DocumentComponent)
                    {
                        var (documentKind, list) = DocumentPropertyClassifier.Classify(
                            new HashSet<string>(names, StringComparer.OrdinalIgnoreCase)
                        );
                        kind = documentKind;
                        allowed = new HashSet<string>(list, StringComparer.OrdinalIgnoreCase);
                    }

                    else
                    {
                        kind = ComponentKindLabel(componentType);
                        allowed = null;
                    }

                    var entries = new List<SurfacePropertyEntry>(names.Count + 1);

                    // The code name. A document component's collection does not carry it (its Name is the
                    // host object's), so it is added here; everywhere else the collection's Name IS the
                    // code name and is shown under the same spelling the editor uses.
                    if (componentType == DocumentComponent)
                    {
                        entries.Add(new SurfacePropertyEntry("(Name)", target, true, false));
                    }

                    for (var idx = 0; idx < names.Count; idx++)
                    {
                        var name = names[idx];

                        if (allowed is not null && !allowed.Contains(name))
                        {
                            continue;
                        }

                        // A leading underscore is a library's own business, the same rule the Object
                        // Browser and the defaults walk already keep - `_Font_Reserved` is nobody's
                        // property. So is anything the library marks hidden or restricted.
                        PropertyTypes.Described? meaning = null;
                        described?.TryGetValue(name, out meaning);

                        if (name.StartsWith('_') || meaning is { Hidden: true })
                        {
                            continue;
                        }

                        using var ownedDocProp = keptProperties is null ? properties.GetItem(name) : null;
                        var property = keptProperties is not null ? keptProperties[idx].Property : ownedDocProp;

                        if (property is null)
                        {
                            continue;
                        }

                        var isCodeName = componentType != DocumentComponent
                            && string.Equals(name, "Name", StringComparison.OrdinalIgnoreCase);
                        var shownName = isCodeName ? "(Name)" : name;

                        // The code name is the VBE's, not the designer library's, so the library has no
                        // say in whether it can be written: it is the rename gesture, and it stays.
                        var row = DescribeProperty(shownName, property, isCodeName ? null : meaning);

                        // AN OBJECT IS NOT A VALUE, and a row that says so helps nobody (the owner,
                        // 2026-08-16: "what about properties that say [object]?"). A FONT is the one
                        // object this panel serves as its parts, the way the control rows do, and a
                        // PICTURE is the one it serves as itself. The rest go: `Controls` and
                        // `ActiveControl` are runtime state the native panel does not show either.
                        if (row.Value == ObjectValue)
                        {
                            // The object comes from the DESIGNER, not from the VBE property wrapper
                            // around it: a Property's own `Value` hands back a font this side cannot
                            // read through, where the designer answers the same font the control rows
                            // read - and the same picture the canvas paints.
                            if (string.Equals(name, "Font", StringComparison.OrdinalIgnoreCase) && typed is not null)
                            {
                                using var font = typed.GetDispId("Font") != DispId.Unknown
                                    ? typed.GetObject("Font")
                                    : null;
                                entries.AddRange(FontRows(font));
                            }

                            else if (FormDesignService.IsPictureSlot(name) && typed is not null)
                            {
                                entries.Add(PictureRow(typed, name));
                            }

                            continue;
                        }

                        // A ROW NOBODY CAN SET IS NOT A PROPERTY OF THE DESIGN (the owner, 2026-08-16:
                        // "if theyre jot settable; dint suow them"). On a UserForm that is `CanPaste`,
                        // `CanUndo` and `CanRedo` - questions about the editing session rather than
                        // about the form, which read False on a form nobody has touched and cannot be
                        // written at all - plus `InsideWidth` and `InsideHeight`, which the canvas
                        // reads for its parity but which a developer cannot type into. A panel is for
                        // setting properties, and everything left in it now can be set.
                        if (!row.Writable)
                        {
                            continue;
                        }

                        entries.Add(row);
                    }

                    // Alphabetical, which puts "(Name)" first: the parenthesis sorts before any letter,
                    // and that is the point of the parenthesis.
                    entries.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase));
                    ShowPropertiesSnapshot(surface, targetKey, target, kind, [.. entries]);
                    Log.Info($"properties: {target} ({kind}), showing {entries.Count} of {count}");
                }

                finally
                {
                    if (keptProperties is not null)
                    {
                        foreach (var (_, kept) in keptProperties)
                        {
                            kept.Dispose();
                        }
                    }
                }
            }

            finally
            {
                var openedDesigner = typed is not null;
                typed?.Dispose();

                if (componentType is 3 or 11 && openedDesigner && !IsDesignerAccessBlocked())
                {
                    FormDesignService.KeepDesignerDown(found);
                }
            }
        }

        catch (Exception ex)
        {
            Log.Error($"properties: {target} could not be read", ex);

            if (!string.Equals(_lastShownPropertiesKey, targetKey, StringComparison.OrdinalIgnoreCase))
            {
                ShowPropertiesSnapshot(
                    surface,
                    targetKey,
                    target,
                    fallbackKind,
                    [new SurfacePropertyEntry("(Name)", target, true, false)]
                );
            }
        }
    }

    /// <summary>
    /// The object whose type library describes what a component's property values MEAN.
    ///
    /// A form's design properties are the DESIGNER's, so that is what a form answers. A DOCUMENT
    /// component's are the HOST object's - the worksheet or the workbook itself, over in Excel's
    /// object model rather than the editor's. Until this, a document component had no designer
    /// and therefore no library, so a worksheet's rows read `Visible -1` and `EnableSelection 0`
    /// where the language says `xlSheetVisible` and `xlNoRestrictions` (the owner, 2026-08-15:
    /// "please update enums for workbook / worksheet properties").
    ///
    /// NOT through the property bag, which was the first attempt and looked right: a VBE
    /// `Property` answers `Object` with its own VALUE, not with the thing it belongs to, so
    /// asking the first property in a worksheet's collection returned Excel's Application and
    /// the panel learned the enums of the wrong class entirely.
    ///
    /// The workbook comes from the same trust-free application route the dirty dots use, and the
    /// sheet is matched by CODE NAME - which is what a document component's name IS, and which
    /// keeps a chart sheet reading a chart's library rather than a neighbouring worksheet's.
    ///
    /// A component with neither keeps the raw numbers, which is what the panel showed before any
    /// of this and is still honest.
    /// </summary>
    private DispatchObject? TypeSourceOf(DispatchObject component, string name, string? projectId)
    {
        try
        {
            var componentType = component.GetInt32("Type");

            if (componentType != DocumentComponent)
            {
                if (IsDesignerAccessBlocked())
                {
                    return null;
                }

                return componentType switch
                {
                    3 => FormDesignService.OpenDesigner(component),
                    11 => component.GetObject("Designer"),
                    _ => null
                };
            }

            if (DisplayFromProjectId(projectId) is not { Length: > 0 } display)
            {
                return null;
            }

            // Not a `using`: the workbook IS the answer for the workbook document, and a caller
            // that owns what it is given cannot be handed something already released.
            var workbook = FindWorkbookByDisplay(display);

            if (workbook is null)
            {
                return null;
            }

            // Word Document and Template objects have no CodeName or Sheets properties; the
            // document object itself is the type source for its document module.
            if (Engine.HostApp.Name == "word")
            {
                return workbook;
            }

            var transferred = false;

            try
            {
                // The workbook document is the one whose code name is the workbook's own.
                if (string.Equals(workbook.GetString("CodeName"), name, StringComparison.OrdinalIgnoreCase))
                {
                    transferred = true;
                    return workbook;
                }

                using var sheets = workbook.GetObject("Sheets");
                return sheets?.FirstItemMatching(
                    sheet => string.Equals(sheet.GetString("CodeName"), name, StringComparison.OrdinalIgnoreCase)
                );
            }

            finally
            {
                if (!transferred)
                {
                    workbook.Dispose();
                }
            }
        }

        catch (Exception ex)
        {
            // Nothing to say the developer can act on: the rows fall back to their raw values,
            // which is a panel that reads worse rather than a panel that lies.
            Log.Info($"properties: no type library for {name} ({ex.GetType().Name})");
            return null;
        }
    }

    /// <summary>
    /// The panel with nothing in it: no object, no rows. What it looks like before anything has
    /// been selected, and what it must go back to when the selection stops existing - a panel
    /// that keeps its last picture is a panel describing something that is not there.
    /// </summary>
    private void ShowNoProperties()
    {
        _lastShownPropertiesKey = null;
        _editorSurface?.ShowProperties(string.Empty, string.Empty, []);
    }

    /// <summary>
    /// Drops an aim at a component that is no longer in the project. True when there is a
    /// different one to fall back to, so the caller may publish again; false when the panel has
    /// been emptied and there is nothing more to do.
    /// </summary>
    private bool ForgetMissingTarget(string missing, EditorSurface surface)
    {
        Log.Info($"properties: {missing} is gone, the panel lets it go");
        _propertiesTarget = null;
        _propertiesProject = null;
        _propertiesControl = null;

        // The shown module, unless the shown module IS the thing that went - which is the case
        // when the removed component was the open one, and is also the guard that keeps the
        // caller's re-entry to a single hop.
        if (
            surface.Module is { Length: > 0 } shown
            && !string.Equals(shown, missing, StringComparison.OrdinalIgnoreCase)
        )
        {
            return true;
        }

        ShowNoProperties();
        return false;
    }

    /// <summary>
    /// A control row's edit: through the designer service, the same write an api `set`
    /// makes, so the panel, the routes and the markup apply stay one operation. A rename
    /// carries the selection with it; the code-behind's handlers stay put, which is the
    /// native designer's own behaviour.
    /// </summary>
    private void OnControlPropertyEdit(
        string formName,
        string controlName,
        string name,
        string value,
        string? projectOverride = null
    )
    {
        if (IsDesignerAccessBlocked())
        {
            _editorSurface?.Notify("Cannot apply form changes while the project or a UserForm is running.");
            return;
        }

        try
        {
            using var component = FindPropertiesComponent(formName, out var foundIn, formName, projectOverride);

            if (component is null)
            {
                _propertiesControl = null;
                PublishProperties();
                return;
            }

            DispatchObject? designer = null;
            var missingDesigner = false;

            try
            {
                designer = FormDesignService.OpenDesigner(component);

                if (designer is null)
                {
                    missingDesigner = true;
                }

                else
                {
                    var property = string.Equals(name, "(Name)", StringComparison.Ordinal) ? "Name" : name;

                    // The panel shows the developer's spelling, the model stores a number: the same
                    // translation the component rows make, on the way in.
                    var stored = value;

                    using (var control = FormDesignService.FindControlNamed(designer, controlName, 0))
                    {
                        if (
                            control is not null
                                && _propertyTypes
                                    .Of(control)
                                    .TryGetValue(property, out var shape)
                        )
                        {
                            stored = PropertyTypes.Unspell(shape, value);
                        }
                    }

                    var display = FormDesignService.SetControlProperty(
                        component,
                        designer,
                        controlName,
                        property,
                        stored,
                        null
                    );
                    Log.Info($"properties: {formName}.{controlName}.{property} = {display}");

                    if (string.Equals(property, "Name", StringComparison.OrdinalIgnoreCase))
                    {
                        _propertiesControl = value;
                    }
                }
            }

            finally
            {
                designer?.Dispose();
                FormDesignService.KeepDesignerDown(component);
            }

            if (missingDesigner)
            {
                _propertiesControl = null;
                PublishProperties();
                return;
            }

            RefreshDesignerTabFor(formName, foundIn);
            PublishProperties();
        }

        catch (Exception ex)
        {
            Log.Error($"properties: {formName}.{controlName}.{name} could not be set", ex);
            _editorSurface?.Notify($"{name}: {ex.Message}");
            PublishProperties();
        }
    }

    /// <summary>
    /// Extender properties that MSForms exposes on the control's site (IControl) rather than on
    /// the inner control coclass's own ITypeInfo. Checked tolerantly per control so a control
    /// without a given extender property (for example, Cancel/Default on a ListBox or TabStop on
    /// an Image) simply omits it.
    /// </summary>
    private static readonly string[] ControlExtenderProperties = [
        "Left", "Top", "Width", "Height", "TabIndex", "TabStop", "Visible", "Tag", "ControlTipText", "HelpContextID",
        "ControlSource", "RowSource", "Cancel", "Default"
    ];

    /// <summary>
    /// Runtime-only or structural properties that MSForms declares on a control's type library
    /// but that the native VBE Properties window does not show at design time.
    /// </summary>
    private static readonly HashSet<string> NotDesignControlProperties = new(StringComparer.OrdinalIgnoreCase)
    {
        "Name", "Parent", "Object", "Application", "Controls", "Pages", "Tabs", "ActiveControl", "Selected",
        "InSelection", "LayoutEffect", "BoundValue", "ListIndex", "TopIndex", "SelStart", "SelLength", "SelText",
        "CurLine", "CurX", "CurTargetX", "List", "Column", "DesignMode", "OldHeight", "OldLeft", "OldTop", "OldWidth",
        "Index"
    };

    /// <summary>
    /// The panel aimed at a CONTROL: enumerates every browsable, settable design-time property
    /// from the live control's own COM type library plus its MSForms site extender properties,
    /// matching what the native Properties window shows (including control-specific properties
    /// such as ListBox.MultiSelect, TextBox.MultiLine, ComboBox.Style, etc.). Font expands into
    /// its editable parts, Picture and MouseIcon use the file picker row, enums offer their
    /// named members, and OLE_COLOR rows show colour swatches.
    /// </summary>
    private void PublishControlProperties(string formName, string controlName)
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        if (IsDesignerAccessBlocked())
        {
            _deferredPublishProperties = true;
            UpdatePolling();
            return;
        }

        try
        {
            using var component = FindPropertiesComponent(formName, out _);

            if (component is null)
            {
                _propertiesControl = null;
                PublishProperties();
                return;
            }

            DispatchObject? designer = null;
            var fallbackToForm = false;

            try
            {
                designer = FormDesignService.OpenDesigner(component);
                using var control = designer is null
                    ? null
                    : FormDesignService.FindControlNamed(designer, controlName, 0);

                if (control is null)
                {
                    // The control is gone (removed, or renamed via markup). Fall back to the form
                    // after releasing the designer handle and putting the designer window down.
                    fallbackToForm = true;
                }

                else
                {
                    var kind = FormDesignService.FriendlyTypeOf(control);
                    var entries = new List<SurfacePropertyEntry> { new("(Name)", controlName, true, false) };

                    var described = _propertyTypes.Describe(control);
                    var candidateNames = new List<string>();
                    var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                    foreach (var name in _propertyTypes.NamesOf(control))
                    {
                        if (seen.Add(name))
                        {
                            candidateNames.Add(name);
                        }
                    }

                    foreach (var extender in ControlExtenderProperties)
                    {
                        if (seen.Add(extender) && control.GetDispId(extender) != DispId.Unknown)
                        {
                            candidateNames.Add(extender);
                        }
                    }

                    foreach (var name in candidateNames)
                    {
                        if (name.StartsWith('_') || NotDesignControlProperties.Contains(name))
                        {
                            continue;
                        }

                        described.TryGetValue(name, out var meaning);

                        if (meaning is { Hidden: true })
                        {
                            continue;
                        }

                        if (string.Equals(name, "Font", StringComparison.OrdinalIgnoreCase))
                        {
                            try
                            {
                                using var font = control.GetDispId("Font") != DispId.Unknown
                                    ? control.GetObject("Font")
                                    : null;
                                entries.AddRange(FontRows(font));
                            }

                            catch
                            {
                                // A control without a readable font shows none.
                            }

                            continue;
                        }

                        if (FormDesignService.IsPictureSlot(name))
                        {
                            if (control.GetDispId(name) != DispId.Unknown)
                            {
                                entries.Add(PictureRow(control, name));
                            }

                            continue;
                        }

                        if (meaning is { Settable: false })
                        {
                            continue;
                        }

                        VarEnum variantKind;
                        string display;

                        try
                        {
                            (variantKind, display) = control.ReadProperty(name);
                        }

                        catch
                        {
                            // Some properties (for example, runtime-only or unsupported on this control
                            // class) decline to read at design time. Skip them rather than failing the
                            // whole panel.
                            continue;
                        }

                        var takesAValue = variantKind is VarEnum.VT_BSTR
                            or VarEnum.VT_BOOL
                            or VarEnum.VT_I2
                            or VarEnum.VT_I4
                            or VarEnum.VT_INT
                            or VarEnum.VT_UI2
                            or VarEnum.VT_UI4
                            or VarEnum.VT_R4
                            or VarEnum.VT_R8
                            or VarEnum.VT_EMPTY
                            or VarEnum.VT_NULL;

                        if (!takesAValue)
                        {
                            continue;
                        }

                        var shape = meaning is null || (meaning.Members is null && !meaning.Colour)
                            ? null
                            : new PropertyTypes.Shape(meaning.Members, meaning.Colour);

                        if (shape is not null)
                        {
                            var spelled = PropertyTypes.Spell(shape, display);
                            var options = shape.Members is { Count: > 0 } members
                                ? members
                                    .Select(member => member.Name)
                                    .ToArray()
                                : null;
                            var swatch = shape.Colour
                                && int.TryParse(
                                    display,
                                    System.Globalization.NumberStyles.Integer,
                                    System.Globalization.CultureInfo.InvariantCulture,
                                    out var ole
                                )
                                ? FormDesignService.OleColorToCss(ole)
                                : null;
                            entries.Add(new SurfacePropertyEntry(name, spelled, true, false, options, swatch));
                        }

                        else if (variantKind == VarEnum.VT_BOOL)
                        {
                            entries.Add(new SurfacePropertyEntry(name, display, true, true));
                        }

                        else if (
                            variantKind is VarEnum.VT_R4
                                or VarEnum.VT_R8
                                && double.TryParse(
                                    display,
                                    System.Globalization.NumberStyles.Float,
                                    System.Globalization.CultureInfo.InvariantCulture,
                                    out var number
                                )
                        )
                        {
                            entries.Add(
                                new SurfacePropertyEntry(name, FormDesignService.FormatNumber(number), true, false)
                            );
                        }

                        else
                        {
                            entries.Add(new SurfacePropertyEntry(name, display, true, false));
                        }
                    }

                    entries.Sort((a, b) => string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase));
                    ShowPropertiesSnapshot(
                        surface,
                        $"{_propertiesProject ?? _shownProject ?? string.Empty}\0{formName}.{controlName}",
                        controlName,
                        kind,
                        [.. entries]
                    );
                    Log.Info($"properties: {formName}.{controlName} ({kind}), showing {entries.Count} control row(s)");
                }
            }

            finally
            {
                designer?.Dispose();
                FormDesignService.KeepDesignerDown(component);
            }

            if (fallbackToForm)
            {
                _propertiesControl = null;
                PublishProperties();
            }
        }

        catch (Exception ex)
        {
            Log.Error($"properties: {formName}.{controlName} could not be read", ex);
        }
    }

    /// <summary>
    /// The sizes a font list offers. This one is WRITTEN DOWN rather than measured, unlike the
    /// faces beside it and unlike everything else in this panel: a point size is a number, not a
    /// capability, so there is nothing to ask the machine. It is the ramp every office
    /// application offers, and the row still takes any number typed into it.
    /// </summary>
    private static readonly string[] FontSizes = [
        "8", "9", "10", "11", "12", "14", "16", "18", "20", "22", "24", "28", "36", "48", "72"
    ];

    /// <summary>
    /// A font as the panel shows one: its parts, each a row a developer can edit, because a font
    /// is the one object-valued property this panel can serve.
    /// </summary>
    private static List<SurfacePropertyEntry> FontRows(DispatchObject? font)
    {
        var rows = new List<SurfacePropertyEntry>(4);

        if (font is null)
        {
            return rows;
        }

        if (FormDesignService.TryText(font, "Name") is { } fontName)
        {
            // The machine's own faces, offered beside the field rather than instead of it (the
            // owner, 2026-08-16: "should font be a drop down selector for all properties?"). The
            // row keeps taking free text, because MSForms stores a face as a string and a form
            // written elsewhere may name a font this machine has never had.
            rows.Add(new SurfacePropertyEntry("Font.Name", fontName, true, false, [.. InstalledFonts.All]));
        }

        if (FormDesignService.TryNumber(font, "Size") is { } fontSize)
        {
            rows.Add(
                new SurfacePropertyEntry("Font.Size", FormDesignService.FormatNumber(fontSize), true, false, FontSizes)
            );
        }

        if (FormDesignService.TryFlag(font, "Bold") is { } bold)
        {
            rows.Add(new SurfacePropertyEntry("Font.Bold", bold ? "True" : "False", true, true));
        }

        if (FormDesignService.TryFlag(font, "Italic") is { } italic)
        {
            rows.Add(new SurfacePropertyEntry("Font.Italic", italic ? "True" : "False", true, true));
        }

        return rows;
    }

    /// <summary>
    /// A picture as the panel shows one: what it HOLDS in the native designer's own words
    /// (`(None)`, `(Bitmap)`, `(Icon)`, `(Metafile)`) and the picture itself as a thumbnail
    /// where there are pixels to show. Writable, because the row's Browse is the write - a
    /// picture is chosen from a file rather than typed.
    /// </summary>
    private static SurfacePropertyEntry PictureRow(DispatchObject owner, string property)
    {
        using var picture = PictureBytes.PictureOn(owner, property);
        return new SurfacePropertyEntry(
            property,
            PictureBytes.Describe(picture),
            true,
            false,
            null,
            null,
            true,
            picture is null ? null : PictureBytes.DataUriOf(picture)
        );
    }

    /// <summary>What a VBE Property whose value is an object reads as, which is the signal the
    /// panel drops the row on.</summary>
    private const string ObjectValue = "[object]";

    private static SurfacePropertyEntry DescribeProperty(
        string shownName,
        DispatchObject property,
        PropertyTypes.Described? meaning
    )
    {
        var shape = meaning is null || (meaning.Members is null && !meaning.Colour)
            ? null
            : new PropertyTypes.Shape(meaning.Members, meaning.Colour);

        try
        {
            var (kind, display) = property.ReadProperty("Value");

            // WRITABLE is a fact about the type, not about the value that came back. The variant
            // rule below was all this had, and it reads `CanPaste` as an editable Boolean - it is
            // a Boolean, and it has no setter (the owner, 2026-08-16, on the rows that say
            // "[object]"; this is the same defect one row over). The library's own PUT is the
            // answer where there is a library; the variant rule stays as the fallback for a
            // component whose type nothing here can reach.
            var takesAValue = kind is VarEnum.VT_BSTR
                or VarEnum.VT_BOOL
                or VarEnum.VT_I2
                or VarEnum.VT_I4
                or VarEnum.VT_INT
                or VarEnum.VT_R4
                or VarEnum.VT_R8
                or VarEnum.VT_EMPTY;
            var writable = takesAValue && (meaning is null || meaning.Settable);

            // The value as the developer WRITES it - fmCycleAllForms rather than 0, &H8000000F&
            // rather than -2147483633 - with the enum's members offered as the row's choices,
            // and a colour's CSS so the row can show the colour itself rather than its digits.
            var spelled = PropertyTypes.Spell(shape, display);
            var options = shape?.Members is { Count: > 0 } members
                ? members
                    .Select(member => member.Name)
                    .ToArray()
                : null;
            var swatch = shape?.Colour == true
                && int.TryParse(
                    display,
                    System.Globalization.NumberStyles.Integer,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out var ole
                )
                ? FormDesignService.OleColorToCss(ole)
                : null;

            return new SurfacePropertyEntry(shownName, spelled, writable, kind == VarEnum.VT_BOOL, options, swatch);
        }

        catch (Exception)
        {
            // Some values refuse to be read in some host states. The property still exists, and a
            // row that says so beats a property that silently vanishes.
            return new SurfacePropertyEntry(shownName, "(unavailable)", false, false);
        }
    }

    /// <summary>Follows the explorer's selection with the properties panel, and nothing else.</summary>
    private void OnComponentSelected(string component, string? project)
    {
        _propertiesTarget = component;
        _propertiesProject = ProjectIdFromDisplay(project);
        _propertiesControl = null;
        PublishProperties();
    }

    /// <summary>
    /// Writes a property the developer edited in the panel, in the type the property currently
    /// holds. A refusal is reported in the editor's own words; a rename is adopted everywhere the
    /// old name was a key.
    /// </summary>
    private void OnPropertyEdit(
        string component,
        string name,
        string value,
        string? capturedTarget = null,
        string? capturedProject = null,
        string? capturedControl = null
    )
    {
        using var activityScope = HostActivity.Enter("propertyEdit", component);

        var activeTarget = capturedTarget ?? _propertiesTarget;
        var activeProject = capturedProject ?? _propertiesProject;
        var activeControl = capturedControl ?? _propertiesControl;

        // The panel aimed at a CONTROL: the edit goes through the designer service - the
        // same write an api `set` makes - and the open designer tab re-projects, liveness
        // and all. The component echo names the control while one is targeted.
        if (
            activeControl is { Length: > 0 } editedControl
            && string.Equals(component, editedControl, StringComparison.OrdinalIgnoreCase)
            && activeTarget is { Length: > 0 } owningForm
        )
        {
            OnControlPropertyEdit(owningForm, editedControl, name, value, activeProject);
            return;
        }

        try
        {
            using var found = FindPropertiesComponent(component, out var foundIn, activeTarget, activeProject);

            if (found is null)
            {
                Log.Info($"properties: {component} no longer exists");
                PublishProperties();
                return;
            }

            var componentType = found.GetInt32("Type");

            if (componentType is 3 or 11 && IsDesignerAccessBlocked())
            {
                _editorSurface?.Notify("Cannot apply form changes while the project or a UserForm is running.");
                return;
            }

            // "(Name)" is the code name, which is the component's own rather than one of the
            // collection's. For a document component the collection's Name is the host object's.
            if (string.Equals(name, "(Name)", StringComparison.Ordinal))
            {
                if (ProjectModeOf(foundIn) != DesignMode)
                {
                    _editorSurface?.Notify($"The editor would not rename '{component}', so nothing was renamed.");
                    PublishProperties();
                    return;
                }

                _editorSurface?.FlushEdits();
                found.SetString("Name", value);

                var actual = found.GetString("Name") ?? value;
                Log.Info($"properties: {component} code name = '{actual}'");

                if (!string.Equals(actual, component, StringComparison.Ordinal))
                {
                    AdoptRename(component, actual, foundIn);
                }

                else
                {
                    PublishProperties();
                }

                return;
            }

            // A PICTURE or dotted form property (such as Font.Name, Font.Size, Font.Bold,
            // Font.Italic) lives on the Designer rather than VBComponent.Properties, so it goes
            // through FormDesignService.SetControlProperty.
            if (FormDesignService.IsPictureSlot(name) || name.Contains('.'))
            {
                if (IsDesignerAccessBlocked())
                {
                    _editorSurface?.Notify("Cannot apply form changes while the project or a UserForm is running.");
                    return;
                }

                DispatchObject? designer = null;
                var missingDesigner = false;

                try
                {
                    designer = FormDesignService.OpenDesigner(found);

                    if (designer is null)
                    {
                        missingDesigner = true;
                    }

                    else
                    {
                        var held = FormDesignService.SetControlProperty(found, designer, null, name, value, null);
                        Log.Info($"properties: {component}.{name} is {held}");
                    }
                }

                finally
                {
                    designer?.Dispose();
                    FormDesignService.KeepDesignerDown(found);
                }

                if (missingDesigner)
                {
                    _editorSurface?.Notify($"{component} has no designer, so {name} was not set.");
                    return;
                }

                RefreshDesignerTabFor(component, foundIn);
                PublishProperties();
                return;
            }

            using var properties = found.GetObject("Properties");
            using var property = properties?.GetItem(name);

            if (property is null)
            {
                Log.Info($"properties: {component}.{name} no longer exists");
                PublishProperties();
                return;
            }

            // The panel shows what the developer WRITES - fmCycleAllForms, xlSheetVeryHidden,
            // &H8000000F& - and the model stores a number, so the name goes back through the type
            // library on the way in. Anything the library does not name passes through untouched,
            // which is how a developer who types the number still gets the number.
            PropertyTypes.Shape? shape = null;
            DispatchObject? typed = null;

            try
            {
                typed = TypeSourceOf(found, component, foundIn);

                if (typed is not null)
                {
                    _propertyTypes
                        .Of(typed)
                        .TryGetValue(name, out shape);
                }
            }

            finally
            {
                var openedDesigner = typed is not null;
                typed?.Dispose();

                if (componentType is 3 or 11 && openedDesigner && !IsDesignerAccessBlocked())
                {
                    FormDesignService.KeepDesignerDown(found);
                }
            }

            var stored = PropertyTypes.Unspell(shape, value);

            var isNameProperty = string.Equals(name, "Name", StringComparison.OrdinalIgnoreCase);

            if (isNameProperty)
            {
                if (ProjectModeOf(foundIn) != DesignMode)
                {
                    _editorSurface?.Notify($"The editor would not rename '{component}', so nothing was renamed.");
                    PublishProperties();
                    return;
                }

                _editorSurface?.FlushEdits();
            }

            using (var decliner = ProjectModeOf(foundIn) == BreakMode ? DialogWatch.DecliningConfirmations() : null)
            {
                if (!WriteProperty(property, stored, out var complaint))
                {
                    var propRefusal = decliner?.Declined == true
                        ? $"{name}: This property cannot be edited here."
                        : $"{name}: {complaint}";
                    _editorSurface?.Notify(propRefusal);
                    PublishProperties();
                    return;
                }

                if (decliner?.Declined == true)
                {
                    _editorSurface?.Notify($"{name}: This property cannot be edited here.");
                    PublishProperties();
                    return;
                }
            }

            Log.Info($"properties: {component}.{name} = '{value}'" + (stored == value ? string.Empty : $" ({stored})"));

            // Renaming changes the key everything else holds: the write baseline, the breakpoint
            // record, the tabs, the explorer, and the name the surface files the document under.
            var renamed = isNameProperty ? found.GetString("Name") : null;

            if (renamed is not null && !string.Equals(renamed, component, StringComparison.Ordinal))
            {
                // A designer tab is keyed by the module's name; AdoptRename re-keys it with
                // everything else, so the tab follows the rename instead of closing.
                AdoptRename(component, renamed, foundIn);
            }

            else
            {
                if (componentType is 2 or 100)
                {
                    // Property edits on classes/documents (such as Instancing -> VB_Exposed) change
                    // the exported attribute header; invalidate the cached header.
                    Sync.ModuleSyncService.InvalidateExportedHeaders(foundIn, component);
                }

                // The Properties panel joins the liveness funnel: a form-level edit made
                // there reaches an open designer tab the way the api routes' edits do.
                RefreshDesignerTabFor(component, foundIn);
                PublishProperties();
            }
        }

        catch (Exception ex)
        {
            // The message is the editor's own thanks to the exception information the dispatch
            // layer captures, and it is the answer to why the edit was refused.
            Log.Error($"properties: {component}.{name} could not be set", ex);
            _editorSurface?.Notify($"{name}: {ex.Message}");
            PublishProperties();
        }
    }

    /// <summary>
    /// Browse, on a picture row: the machine's own file dialog, and then the ordinary property
    /// edit with the path it answered.
    ///
    /// The dialog is the HOST's because a page cannot raise one that hands back a path - the same
    /// reason the sync dialog's folder button asks this side. It is modal to the editor's own
    /// window, so it cannot end up behind what the developer is looking at, and closing it
    /// without choosing writes nothing at all.
    /// </summary>
    private void OnPicturePick(
        string component,
        string property,
        string? capturedTarget = null,
        string? capturedProject = null,
        string? capturedControl = null
    )
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        surface.RunOnHostThread(
            () =>
            {
                if (IsDesignerAccessBlocked())
                {
                    surface.Notify("Cannot apply form changes while the project or a UserForm is running.");
                    return;
                }

                var chosen = FilePicker.Choose(
                    CodePaneTracker.MainWindow(),
                    HostText(
                        "ui.vbide.native.dialog.choosePicture",
                        "Choose a picture for {property}",
                        ("property", property)
                    ),
                    // The kinds OleLoadPicturePath reads, which is the set the native designer's own
                    // dialog offers. Listed apart as well as together, because a developer looking
                    // for one icon among four hundred bitmaps wants the list narrowed.
                    [
                        (
                            HostText("ui.vbide.native.filter.pictures", "Pictures"),
                            "*.bmp;*.dib;*.gif;*.jpg;*.jpeg;*.png;*.ico;*.cur;*.wmf;*.emf"
                        ),
                        (HostText("ui.vbide.native.filter.bitmaps", "Bitmaps"), "*.bmp;*.dib"),
                        (HostText("ui.vbide.native.filter.icons", "Icons"), "*.ico;*.cur"),
                        (HostText("ui.vbide.native.filter.metafiles", "Metafiles"), "*.wmf;*.emf"),
                        (HostText("ui.vbide.native.filter.allFiles", "All Files"), "*.*")
                    ],
                    _lastPictureFolder
                );

                if (chosen is null)
                {
                    return;
                }

                // Where they were last, so the next picture is chosen from the same folder rather
                // than from wherever the dialog would open on its own.
                _lastPictureFolder = Path.GetDirectoryName(chosen);
                OnPropertyEdit(component, property, chosen, capturedTarget, capturedProject, capturedControl);
            }
        );
    }

    /// <summary>The folder the last picture came from, so the dialog opens there again. Session
    /// state rather than a setting: it follows the work, and nothing should outlive the session.</summary>
    private string? _lastPictureFolder;

    /// <summary>
    /// Writes a value into a property in the type the property holds now. False with a complaint
    /// when the text cannot become that type; the write itself may still throw, and that is the
    /// editor refusing rather than the value failing to parse.
    /// </summary>
    private static bool WriteProperty(DispatchObject property, string value, out string complaint)
    {
        complaint = string.Empty;

        switch (property.GetVarType("Value"))
        {
            case VarEnum.VT_BOOL:
                if (bool.TryParse(value, out var flag))
                {
                    property.SetBool("Value", flag);
                    return true;
                }

                complaint = $"'{value}' is not True or False.";
                return false;

            case VarEnum.VT_I2 or VarEnum.VT_I4 or VarEnum.VT_INT:
                if (int.TryParse(value, System.Globalization.CultureInfo.InvariantCulture, out var number))
                {
                    property.SetInt32("Value", number);
                    return true;
                }

                complaint = $"'{value}' is not a whole number.";
                return false;

            case VarEnum.VT_R4 or VarEnum.VT_R8:
                if (double.TryParse(value, System.Globalization.CultureInfo.InvariantCulture, out var real))
                {
                    property.SetDouble("Value", real);
                    return true;
                }

                complaint = $"'{value}' is not a number.";
                return false;

            case VarEnum.VT_BSTR or VarEnum.VT_EMPTY:
                property.SetString("Value", value);
                return true;

            default:
                complaint = "This property cannot be edited here.";
                return false;
        }
    }
}
