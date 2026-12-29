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
    /// <summary>The referenced type libraries, loaded on the browser's first question.</summary>
    private TypeLibraryCatalog? _typeLibraries;

    private void InvalidateTypeLibraries()
    {
        _typeLibraries?.Dispose();
        _typeLibraries = null;
    }

    /// <summary>
    /// The catalog of every library the open projects reference, built once. References are
    /// read through the same object model the rest of the session lives on; a reference whose
    /// file is missing or refuses to load is skipped with a log line, not a failure.
    /// </summary>
    private TypeLibraryCatalog TypeLibraries()
    {
        if (_typeLibraries is not null)
        {
            return _typeLibraries;
        }

        var catalog = new TypeLibraryCatalog();

        try
        {
            using var projects = _editor.GetObject("VBProjects");
            var projectCount = projects?.GetInt32("Count") ?? 0;

            for (var p = 1; p <= projectCount; p++)
            {
                try
                {
                    using var project = projects!.GetItem(p);

                    if (project is null || ProjectReader.IsLocked(project))
                    {
                        continue;
                    }

                    using var references = project.GetObject("References");
                    var referenceCount = references?.GetInt32("Count") ?? 0;

                    for (var r = 1; r <= referenceCount; r++)
                    {
                        try
                        {
                            using var reference = references!.GetItem(r);

                            if (reference is null || reference.GetBool("IsBroken"))
                            {
                                continue;
                            }

                            var name = reference.GetString("Name");
                            var description = reference.GetString("Description");
                            var path = reference.GetString("FullPath");

                            if (name is { Length: > 0 } && path is { Length: > 0 })
                            {
                                catalog.AddLibrary(name, description ?? name, path);
                            }
                        }

                        catch (Exception ex)
                        {
                            Log.Verbose($"typelib: a reference could not be read ({ex.GetType().Name})");
                        }
                    }
                }

                catch (Exception ex)
                {
                    Log.Verbose($"typelib: project {p} references could not be read ({ex.GetType().Name})");
                }
            }
        }

        catch (Exception ex)
        {
            Log.Info($"typelib: the references could not be enumerated ({ex.GetType().Name})");
        }

        _typeLibraries = catalog;
        return catalog;
    }

    /// <summary>The floating Object Browser window, kept across closes once opened.</summary>
    private BrowserPalette? _browserPalette;

    /// <summary>
    /// Summons the Object Browser: a floating themed window of our own (developer,
    /// 2026-08-05), browsing the open projects and every referenced type library. Opened
    /// once and hidden on close, so a second summons brings the same view straight back.
    /// </summary>
    private void OpenBrowserPalette()
    {
        if (_browserPalette is not null)
        {
            _browserPalette.Present();
            return;
        }

        var palette = BrowserPalette.Open(
            _frame,
            _editorSurface?.Browser,
            UserPreferences,
            _settings.EffectiveLanguage
        );

        if (palette is null)
        {
            _editorSurface?.Notify("The Object Browser window could not be opened.");
            return;
        }

        palette.LibrariesRequested = BrowseLibraries;
        palette.TypesRequested = BrowseTypes;
        palette.MembersRequested = BrowseMembers;
        palette.NavigateRequested = (module, line, project) =>
        {
            // The editor's window comes forward first: the palette holds the foreground,
            // and a navigation nobody can see is a navigation that did not happen.
            if (_frame != 0)
            {
                Win32.SetForegroundWindow(_frame);
            }

            GoTo(module, line, 1, project);
        };

        DressTitleBar(palette.Handle, FramesLight(), _pageGround);
        palette.ShowTheme(FramesLight(), _pageShowsTheme, _settings.EffectiveLanguage);
        _browserPalette = palette;
        ScaleInterface();
    }

    /// <summary>
    /// What the Browser lists at its top level: the open projects first - the developer's
    /// own code is what they browse most - then every referenced type library.
    /// </summary>
    private ObLibraryRow[] BrowseLibraries()
    {
        var rows = new List<ObLibraryRow>();

        try
        {
            using var projects = _editor.GetObject("VBProjects");
            var count = projects?.GetInt32("Count") ?? 0;

            for (var p = 1; p <= count; p++)
            {
                using var project = projects!.GetItem(p);

                if (project is null)
                {
                    continue;
                }

                var identity = ProjectReader.Identity(project);
                rows.Add(new ObLibraryRow(identity.DisplayName, project.GetString("Name") ?? "VBA project", "project"));
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"object browser: the projects could not be listed ({ex.GetType().Name})");
        }

        foreach (var row in TypeLibraries().Libraries())
        {
            rows.Add(new ObLibraryRow(row.Name, row.Description, "library"));
        }

        Log.Verbose($"object browser: {rows.Count} librarie(s)");
        return [.. rows];
    }

    /// <summary>A library's types: a project answers with its modules, a typelib with its catalog.</summary>
    private ObTypeRow[] BrowseTypes(string library)
    {
        using var project = FindProjectByDisplayName(library);

        if (project is not null)
        {
            var rows = new List<ObTypeRow>();

            try
            {
                using var components = project.GetObject("VBComponents");
                var count = components?.GetInt32("Count") ?? 0;

                for (var i = 1; i <= count; i++)
                {
                    using var component = components!.GetItem(i);
                    var name = component?.GetString("Name");

                    if (name is { Length: > 0 })
                    {
                        rows.Add(new ObTypeRow(name, ComponentKind(component!.GetInt32("Type"))));
                    }
                }
            }

            catch (Exception ex)
            {
                Log.Verbose($"object browser: {library}'s modules could not be listed ({ex.GetType().Name})");
            }

            Log.Verbose($"object browser: {library} -> {rows.Count} module(s)");
            return [.. rows];
        }

        var types = TypeLibraries().TypesOf(library) ?? [];
        Log.Verbose($"object browser: {library} -> {types.Count} type(s)");
        return [.. types.Select(row => new ObTypeRow(row.Name, row.Kind))];
    }

    /// <summary>
    /// A type's members. A project module's are read from its own code, line numbers and
    /// all, which is what makes them navigable; a typelib's come from the catalog.
    /// </summary>
    private void BrowseMembers(string library, string type, Action<ObMemberRow[]> reply)
    {
        var projectId = ProjectIdFromDisplay(library);

        if (projectId is not null)
        {
            var members = ScanProjectMembers(type, projectId);
            Log.Verbose($"object browser: {library}.{type} -> {members.Length} member(s) from code");
            reply(members);
            return;
        }

        var rows = TypeLibraries().MembersOf(library, type) ?? [];
        Log.Verbose($"object browser: {library}.{type} -> {rows.Count} member(s)");
        reply([.. rows.Select(row => new ObMemberRow(row.Name, row.Kind, row.Signature, row.Description, 0))]);
    }

    /// <summary>A module's members, read from the module itself.</summary>
    private ObMemberRow[] ScanProjectMembers(string module, string projectId)
    {
        try
        {
            using var component = FindComponent(module, projectId, out _);
            var obDisplay = DisplayFromProjectId(projectId);
            var source = _editorSurface?.TryGetPendingDocText(module, obDisplay, out var pendingObSource) == true
                ? pendingObSource
                : component is null ? null : ProjectReader.ReadSource(component);

            if (source is null)
            {
                return [];
            }

            var descriptions = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var saved = Xlide.Vbe.Core.Vba.SavedModules.For(projectId);

            if (saved?.Knows(module) == true && saved.AttributesOf(module) is { } attrs)
            {
                foreach (var (name, member) in attrs.Members)
                {
                    if (!string.IsNullOrWhiteSpace(member.Description))
                    {
                        descriptions[name] = member.Description;
                    }
                }

                foreach (var (name, desc) in attrs.VariableDescriptions)
                {
                    if (!string.IsNullOrWhiteSpace(desc))
                    {
                        descriptions[name] = desc;
                    }
                }
            }

            // Live annotations in the module's code override or fill in descriptions not yet saved.
            foreach (var annotation in Xlide.Vbe.Core.Vba.AttributeAnnotations.Read(source).Annotations)
            {
                if (
                    annotation.Kind is Xlide.Vbe.Core.Vba.AnnotationKind.Description
                        or Xlide.Vbe.Core.Vba.AnnotationKind.VariableDescription
                        && annotation.Target is { Length: > 0 } target
                        && !string.IsNullOrWhiteSpace(annotation.Argument)
                )
                {
                    descriptions[target] = annotation.Argument;
                }
            }

            return ScanModuleMembers(source, descriptions);
        }

        catch (Exception ex)
        {
            Log.Verbose($"object browser: {module} could not be read ({ex.GetType().Name})");
            return [];
        }
    }

    /// <summary>The Browser's word for a component type number.</summary>
    private static string ComponentKind(int componentType) => componentType switch
    {
        2 => "class",
        3 => "form",
        100 => "document",
        _ => "module"
    };

    /// <summary>
    /// Finds a module's members by reading its declarations: procedures, module-level
    /// variables and constants, events, API declares, and Enum and Type blocks. A line
    /// scan, not a parse - it reads the declaration lines the developer wrote and skips
    /// procedure bodies, which is exactly the list the Browser shows.
    /// </summary>
    private static ObMemberRow[] ScanModuleMembers(string source, Dictionary<string, string>? descriptions = null)
    {
        string DescriptionOf(string name) =>
            descriptions is not null && descriptions.TryGetValue(name, out var desc) ? desc : string.Empty;

        var members = new List<ObMemberRow>();
        var lines = source
            .Replace("\r\n", "\n")
            .Split('\n');
        var inProcedure = false;
        var inBlock = false;

        for (var i = 0; i < lines.Length; i++)
        {
            var line = lines[i].Trim();

            if (line.Length == 0 || line.StartsWith('\''))
            {
                continue;
            }

            if (inBlock)
            {
                if (StartsWithKeyword(line, "End Enum") || StartsWithKeyword(line, "End Type"))
                {
                    inBlock = false;
                }

                continue;
            }

            if (inProcedure)
            {
                if (
                    StartsWithKeyword(line, "End Sub")
                    || StartsWithKeyword(line, "End Function")
                    || StartsWithKeyword(line, "End Property")
                )
                {
                    inProcedure = false;
                }

                continue;
            }

            // The access modifiers say nothing about what follows; strip them and look.
            var rest = line;
            var hadModifier = false;

            while (
                TakeKeyword(ref rest, "Public")
                || TakeKeyword(ref rest, "Private")
                || TakeKeyword(ref rest, "Friend")
                || TakeKeyword(ref rest, "Global")
                || TakeKeyword(ref rest, "Static")
            )
            {
                hadModifier = true;
            }

            var signature = line
                .TrimEnd('_')
                .TrimEnd();
            var lineNumber = i + 1;

            if (TakeKeyword(ref rest, "Declare"))
            {
                _ = TakeKeyword(ref rest, "PtrSafe");
                var kind = TakeKeyword(ref rest, "Function") ? "Function" : TakeKeyword(ref rest, "Sub") ? "Sub" : null;

                if (kind is not null && LeadingIdentifier(rest) is { Length: > 0 } declared)
                {
                    members.Add(new ObMemberRow(declared, kind, signature, DescriptionOf(declared), lineNumber));
                }
            }

            else if (TakeKeyword(ref rest, "Sub"))
            {
                AddNamed(members, rest, "Sub", signature, lineNumber, descriptions);
                inProcedure = true;
            }

            else if (TakeKeyword(ref rest, "Function"))
            {
                AddNamed(members, rest, "Function", signature, lineNumber, descriptions);
                inProcedure = true;
            }

            else if (TakeKeyword(ref rest, "Property"))
            {
                _ = TakeKeyword(ref rest, "Get") || TakeKeyword(ref rest, "Let") || TakeKeyword(ref rest, "Set");

                // Get, Let, and Set share the one name; the Browser lists it once.
                var name = LeadingIdentifier(rest);

                if (
                    name.Length > 0
                    && !members.Exists(m => string.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase))
                )
                {
                    members.Add(new ObMemberRow(name, "Property", signature, DescriptionOf(name), lineNumber));
                }

                inProcedure = true;
            }

            else if (TakeKeyword(ref rest, "Enum"))
            {
                AddNamed(members, rest, "Enum", signature, lineNumber, descriptions);
                inBlock = true;
            }

            else if (TakeKeyword(ref rest, "Type"))
            {
                AddNamed(members, rest, "Type", signature, lineNumber, descriptions);
                inBlock = true;
            }

            else if (TakeKeyword(ref rest, "Const"))
            {
                AddNamed(members, rest, "Const", signature, lineNumber, descriptions);
            }

            else if (TakeKeyword(ref rest, "Event"))
            {
                AddNamed(members, rest, "Event", signature, lineNumber, descriptions);
            }

            else if (TakeKeyword(ref rest, "WithEvents"))
            {
                AddNamed(members, rest, "Field", signature, lineNumber, descriptions);
            }

            else if (hadModifier || TakeKeyword(ref rest, "Dim"))
            {
                // A declaration line can carry several names: Dim a As Long, b As String.
                foreach (var piece in rest.Split(','))
                {
                    var name = LeadingIdentifier(piece.Trim());

                    if (name.Length > 0)
                    {
                        members.Add(new ObMemberRow(name, "Field", piece.Trim(), DescriptionOf(name), lineNumber));
                    }
                }
            }
        }

        return [.. members];
    }

    private static void AddNamed(
        List<ObMemberRow> members,
        string rest,
        string kind,
        string signature,
        int line,
        Dictionary<string, string>? descriptions
    )
    {
        var name = LeadingIdentifier(rest);

        if (name.Length > 0)
        {
            var description = descriptions is not null && descriptions.TryGetValue(name, out var desc)
                ? desc
                : string.Empty;
            members.Add(new ObMemberRow(name, kind, signature, description, line));
        }
    }

    /// <summary>Whether the line begins with the keyword as a whole word.</summary>
    private static bool StartsWithKeyword(string text, string keyword) =>
        text.StartsWith(keyword, StringComparison.OrdinalIgnoreCase)
            && (text.Length == keyword.Length || !IsIdentifierChar(text[keyword.Length]));

    /// <summary>Consumes a leading keyword and the space after it, reporting whether it was there.</summary>
    private static bool TakeKeyword(ref string text, string keyword)
    {
        if (!StartsWithKeyword(text, keyword))
        {
            return false;
        }

        text = text[keyword.Length..].TrimStart();
        return true;
    }

    /// <summary>The identifier the text starts with, or empty.</summary>
    private static string LeadingIdentifier(string text)
    {
        var end = 0;

        while (end < text.Length && IsIdentifierChar(text[end]))
        {
            end++;
        }

        return text[..end];
    }

    private static bool IsIdentifierChar(char c) => char.IsLetterOrDigit(c) || c == '_';

    private string? ResolveSearchProjectId(string scope)
    {
        if (scope is not ("module" or "project"))
        {
            return null;
        }

        if (!string.IsNullOrWhiteSpace(_shownProject))
        {
            return _shownProject;
        }

        try
        {
            using var active = _editor.GetObject("ActiveVBProject");
            return active is not null ? ProjectReader.Identity(active).Id : null;
        }

        catch (Exception)
        {
            return null;
        }
    }
}
