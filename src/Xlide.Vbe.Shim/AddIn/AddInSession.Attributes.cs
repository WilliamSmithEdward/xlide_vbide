using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Core.Vba;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;

namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// Annotations that control the attributes the code pane cannot show.
///
/// A VBA module carries attributes the editor hides and offers no way to set: VB_PredeclaredId
/// (a class with a default instance), VB_Description (what IntelliSense says about a module or a
/// member), VB_UserMemId (the default member, and the enumerator For Each walks), the Excel macro
/// hotkey, and a variable's description. They decide real behaviour and they are invisible. The
/// Rubberduck convention puts each one in the code as a comment - '@PredeclaredId,
/// '@Description("...") and the rest - where it can be read, diffed and edited, and this file makes
/// the module match what the comments say.
///
/// THREE SURFACES, ONE TRUTH. The drift between what the annotations say and what the saved module
/// carries is computed on every analysis pass from the snapshot the pass already read, and
/// published as findings in the Problems pane: an annotation not yet applied, an attribute nothing
/// annotates, an annotation that cannot mean anything where it sits. Each finding offers its fix
/// as a quick fix - apply the module's annotations, add the missing annotation, or take the
/// attribute away - and a hover on an annotation says what it writes and what the module has now.
///
/// THE ONE WAY TO WRITE AN ATTRIBUTE is an import. The code pane rejects an Attribute line, the
/// object model has no property for one, and the only dialog that sets one is modal. So applying
/// exports the module to a temporary file, rewrites exactly the attribute lines the annotations
/// name, removes the component and imports the file back under the same name. That is a designed
/// exception to this product's rule against reading files it writes: the file is read by the
/// editor, not by us, and it is the editor's own import path - the same one the sync feature
/// creates modules through. It costs the module its undo history and its native breakpoints; the
/// breakpoints are put back from this session's own record, and the tab is reopened where it was.
/// A document module cannot be imported, so its annotations are reported as inapplicable rather
/// than silently ignored; a form is not offered yet.
///
/// Until the workbook is saved the saved package does not carry what was applied, so the applied
/// set is ASSERTED to <see cref="SavedModules"/>, which answers from it - for the drift, for the
/// analyzer's predeclared-class seed, and for the api - until the file is saved and read again.
/// </summary>
internal sealed partial class AddInSession
{
    /// <summary>The attribute findings of every project, replaced per project on each pass.</summary>
    private readonly Dictionary<string, List<Finding>> _attributeFindings = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The drift items behind those findings, by project and module, for the fixes and the api.</summary>
    private readonly Dictionary<string, IReadOnlyList<DriftItem>> _attributeDrift = new(
        StringComparer.OrdinalIgnoreCase
    );

    /// <summary>
    /// Per project, each module's kind and whether its code carries '@PredeclaredId, from the last
    /// pass. For the fix a class used as a value offers (<see cref="PredeclareCodeActions"/>),
    /// which has to know, off the worker thread, whether the name is a class and what it says.
    /// </summary>
    private readonly Dictionary<string, Dictionary<string, (
        string Kind,
        bool AnnotatedPredeclared
    )>> _annotationShapes = new(StringComparer.OrdinalIgnoreCase);
    private const int StandardModuleType = 1;
    private const int ClassModuleType = 2;
    private const int UserFormModuleType = 3;

    private static string DriftKey(string projectId, string module) => $"{projectId}\0{module}";

    private void AdoptAttributeProjectRename(string oldId, string newId)
    {
        if (string.Equals(oldId, newId, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        lock (_attributeFindings)
        {
            if (_attributeFindings.Remove(oldId, out var findings))
            {
                _attributeFindings[newId] =
                [
                    .. findings.Select(
                        f => string.Equals(f.Project, oldId, StringComparison.OrdinalIgnoreCase)
                            ? f with { Project = newId }
                            : f
                    )
                ];
            }
        }

        lock (_annotationShapes)
        {
            if (_annotationShapes.Remove(oldId, out var shapes))
            {
                _annotationShapes[newId] = shapes;
            }
        }

        var prefix = oldId + "\0";

        lock (_attributeDrift)
        {
            foreach (var (key, drift) in _attributeDrift.ToArray())
            {
                if (key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    _attributeDrift.Remove(key);
                    _attributeDrift[newId + key[oldId.Length..]] = drift;
                }
            }
        }
    }

    /// <summary>Every attribute finding, for the Problems pane and the problems route.</summary>
    private List<Finding> AttributeFindings()
    {
        var filterByKnownProjects = !_projectNames.IsEmpty;

        lock (_attributeFindings)
        {
            var results = new List<Finding>();

            foreach (var (projectId, list) in _attributeFindings)
            {
                if (filterByKnownProjects && !_projectNames.ContainsKey(projectId))
                {
                    continue;
                }

                var display = DisplayFromProjectId(projectId);

                if (IsProjectIgnored(projectId, display, _projectVbaNames.GetValueOrDefault(projectId)))
                {
                    continue;
                }

                results.AddRange(list);
            }

            return results;
        }
    }

    /// <summary>
    /// Drops cached attribute findings, drift items, and annotation shapes for closed workbooks,
    /// republishing the Problems pane and editor markers if any attribute findings went away.
    /// </summary>
    private void ForgetAttributeState(IReadOnlyCollection<string> liveProjectIds)
    {
        var live = new HashSet<string>(liveProjectIds, StringComparer.OrdinalIgnoreCase);

        var droppedFindings = false;

        lock (_attributeFindings)
        {
            foreach (var id in _attributeFindings.Keys
                .Where(id => !live.Contains(id))
                .ToList())
            {
                if (_attributeFindings.Remove(id, out var removed) && removed.Count > 0)
                {
                    droppedFindings = true;
                }
            }
        }

        lock (_annotationShapes)
        {
            foreach (var id in _annotationShapes.Keys
                .Where(id => !live.Contains(id))
                .ToList())
            {
                _annotationShapes.Remove(id);
            }
        }

        lock (_attributeDrift)
        {
            foreach (var key in _attributeDrift.Keys.ToList())
            {
                var cut = key.IndexOf('\0', StringComparison.Ordinal);
                var owner = cut < 0 ? key : key[..cut];

                if (!live.Contains(owner))
                {
                    _attributeDrift.Remove(key);
                }
            }
        }

        if (droppedFindings)
        {
            PublishFindingsToSurface();
            PublishMarkersToSurface();
        }
    }

    /// <summary>
    /// Drops cached attribute findings, drift items, and annotation shapes for any project that
    /// is now ignored (#344), republishing the Problems pane and editor markers if anything cleared.
    /// </summary>
    private void ForgetIgnoredAttributeState()
    {
        var kept = new List<string>();

        lock (_attributeFindings)
        {
            foreach (var id in _attributeFindings.Keys)
            {
                if (!IsProjectIgnored(id, DisplayFromProjectId(id)))
                {
                    kept.Add(id);
                }
            }
        }

        lock (_annotationShapes)
        {
            foreach (var id in _annotationShapes.Keys)
            {
                if (
                    !IsProjectIgnored(id, DisplayFromProjectId(id))
                    && !kept.Contains(id, StringComparer.OrdinalIgnoreCase)
                )
                {
                    kept.Add(id);
                }
            }
        }

        ForgetAttributeState(kept);
    }

    /// <summary>
    /// The drift of a whole project, from the snapshot an analysis pass just read. Runs on the
    /// pass's worker thread; the saved package is read through SavedModules' own guarded cache.
    /// Republishes the findings through a hop to the host thread only when they changed.
    /// </summary>
    private void RememberAttributeDrift(string projectId, IReadOnlyList<EngineModule> modules)
    {
        if (
            (!_projectNames.IsEmpty && !_projectNames.ContainsKey(projectId))
            || IsProjectIgnored(
                projectId,
                DisplayFromProjectId(projectId),
                _projectVbaNames.GetValueOrDefault(projectId)
            )
        )
        {
            return;
        }

        var findings = new List<Finding>();
        var saved = SavedModules.For(projectId);
        var shapes = new Dictionary<string, (string Kind, bool AnnotatedPredeclared)>(StringComparer.OrdinalIgnoreCase);
        var drifts = new List < (string Key, IReadOnlyList<DriftItem> Drift) > (modules.Count);
        var keep = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var module in modules)
        {
            var annotations = AttributeAnnotations.Read(module.Source);
            shapes[module.ModuleName] = (
                module.Type,
                annotations.Annotations.Any(one => one.Kind == AnnotationKind.PredeclaredId)
            );
            var drift = DriftFor(saved, module.ModuleName, module.Type, module.Source, annotations);
            var key = DriftKey(projectId, module.ModuleName);
            keep.Add(key);
            drifts.Add((key, drift));

            foreach (var item in drift)
            {
                if (FindingOf(item, module.ModuleName, module.Source, projectId) is { } finding)
                {
                    findings.Add(finding);
                }
            }
        }

        if (
            (!_projectNames.IsEmpty && !_projectNames.ContainsKey(projectId))
            || IsProjectIgnored(
                projectId,
                DisplayFromProjectId(projectId),
                _projectVbaNames.GetValueOrDefault(projectId)
            )
        )
        {
            return;
        }

        var prefix = DriftKey(projectId, string.Empty);

        lock (_attributeDrift)
        {
            foreach (var stale in _attributeDrift.Keys
                .Where(key => key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) && !keep.Contains(key))
                .ToList())
            {
                _attributeDrift.Remove(stale);
            }

            foreach (var (key, drift) in drifts)
            {
                _attributeDrift[key] = drift;
            }
        }

        lock (_annotationShapes)
        {
            _annotationShapes[projectId] = shapes;
        }

        bool changed;

        lock (_attributeFindings)
        {
            var before = _attributeFindings.TryGetValue(projectId, out var held) ? held : [];
            changed = before.Count != findings.Count
                || before
                    .Zip(findings)
                    .Any(pair => pair.First != pair.Second);
            _attributeFindings[projectId] = findings;
        }

        if (changed)
        {
            Log.Verbose(
                $"attributes: {System.IO.Path.GetFileName(projectId)} has {findings.Count} annotation finding(s)"
            );
            _editorSurface?.RunOnHostThread(() =>
            {
                PublishFindingsToSurface();
                PublishMarkersToSurface();
            });
        }
    }

    private static IReadOnlyList<DriftItem> DriftFor(SavedModules? saved, string module, string kind, string source) =>
        DriftFor(saved, module, kind, source, AttributeAnnotations.Read(source));

    private static IReadOnlyList<DriftItem> DriftFor(
        SavedModules? saved,
        string module,
        string kind,
        string source,
        ModuleAnnotations annotations
    )
    {
        if (annotations.Annotations.Count == 0 && annotations.Problems.Count == 0 && saved?.Knows(module) != true)
        {
            return [];
        }

        var actual = saved?.Knows(module) == true ? saved.AttributesOf(module) : null;
        return AttributeDrift.Between(source, annotations, actual, kind, module);
    }

    private Finding? FindingOf(DriftItem item, string module, string source, string projectId)
    {
        var severity = EffectiveAttributeSeverity(item.Code, item.Severity);

        if (severity is null)
        {
            return null;
        }

        var length = LineLength(source, item.Line);
        return new Finding(
            module,
            item.Code,
            item.Message,
            severity,
            item.Line,
            1,
            item.Line,
            Math.Max(2, length + 1),
            projectId
        );
    }

    private string? EffectiveAttributeSeverity(string code, string defaultSeverity)
    {
        var overrides = _settings.AnalysisRuleSeverityOverrides;

        if (overrides is null || !overrides.TryGetValue(code, out var asked))
        {
            return defaultSeverity;
        }

        return asked.ToLowerInvariant() switch
        {
            "off" => null,
            "error" => "error",
            "warning" => "warning",
            "info" or "information" => "info",
            "hint" => "hint",
            _ => defaultSeverity
        };
    }

    /// <summary>
    /// Recomputes published attribute findings when machine-wide rule severity overrides change,
    /// so setting a rule such as `annotation-not-applicable` to `off` takes effect immediately.
    /// </summary>
    private void RefreshAttributeFindingsForSeverityOverrides()
    {
        var changed = false;
        Dictionary<string, List<(string Module, IReadOnlyList<DriftItem> Drift)>> byProject = new(
            StringComparer.OrdinalIgnoreCase
        );

        lock (_attributeDrift)
        {
            foreach (var (key, drift) in _attributeDrift)
            {
                var cut = key.IndexOf('\0', StringComparison.Ordinal);

                if (cut <= 0)
                {
                    continue;
                }

                var proj = key[..cut];
                var mod = key[(cut + 1)..];

                if (!byProject.TryGetValue(proj, out var list))
                {
                    list = [];
                    byProject[proj] = list;
                }

                list.Add((mod, drift));
            }
        }

        lock (_attributeFindings)
        {
            foreach (var (proj, entries) in byProject)
            {
                var rebuilt = new List<Finding>();

                foreach (var (mod, drift) in entries)
                {
                    foreach (var item in drift)
                    {
                        var severity = EffectiveAttributeSeverity(item.Code, item.Severity);

                        if (severity is null)
                        {
                            continue;
                        }

                        var existing = _attributeFindings.TryGetValue(proj, out var prev)
                            ? prev.Find(
                                f => string.Equals(f.Module, mod, StringComparison.OrdinalIgnoreCase)
                                    && f.StartLine == item.Line
                                    && string.Equals(f.Code, item.Code, StringComparison.OrdinalIgnoreCase)
                            )
                            : null;
                        var endCol = existing?.EndColumn ?? 2;
                        rebuilt.Add(
                            new Finding(mod, item.Code, item.Message, severity, item.Line, 1, item.Line, endCol, proj)
                        );
                    }
                }

                var before = _attributeFindings.TryGetValue(proj, out var held) ? held : [];

                if (
                    before.Count != rebuilt.Count
                    || before
                        .Zip(rebuilt)
                        .Any(pair => pair.First != pair.Second)
                )
                {
                    changed = true;
                }

                _attributeFindings[proj] = rebuilt;
            }
        }

        if (changed)
        {
            PublishFindingsToSurface();
            PublishMarkersToSurface();
        }
    }

    private static int LineLength(string source, int line)
    {
        if (line < 1)
        {
            return 0;
        }

        var start = OffsetOfLine(source, line);
        var end = source.IndexOf('\n', start);

        if (end < 0)
        {
            end = source.Length;
        }

        if (end > start && source[end - 1] == '\r')
        {
            end--;
        }

        return end - start;
    }

    /// <summary>The 1-based line a character offset of the source falls on.</summary>
    private static int LineOfOffset(string source, int offset)
    {
        var line = 1;

        for (var at = 0; at < Math.Min(offset, source.Length); at++)
        {
            if (source[at] == '\n')
            {
                line++;
            }
        }

        return line;
    }

    /// <summary>The character offset at which a 1-based line starts.</summary>
    private static int OffsetOfLine(string source, int line)
    {
        var offset = 0;
        var seen = 1;

        while (seen < line && offset < source.Length)
        {
            var next = source.IndexOf('\n', offset);

            if (next < 0)
            {
                return source.Length;
            }

            offset = next + 1;
            seen++;
        }

        return offset;
    }

    /// <summary>
    /// The quick fixes the attribute findings of the shown module offer over a span, alongside the
    /// engine's own. An annotation not applied offers the apply; an attribute nothing annotates
    /// offers the annotation as a text edit and the removal as a host action.
    /// </summary>
    private SurfaceCodeAction[] AttributeCodeActions(
        string module,
        string? projectId,
        string source,
        int start,
        int end
    )
    {
        if (projectId is null)
        {
            return [];
        }

        IReadOnlyList<DriftItem> drift;

        lock (_attributeDrift)
        {
            if (!_attributeDrift.TryGetValue(DriftKey(projectId, module), out var held))
            {
                return [];
            }

            drift = held;
        }

        var firstLine = LineOfOffset(source, start);
        var lastLine = LineOfOffset(source, end);
        var display = DisplayFromProjectId(projectId);
        var actions = new List<SurfaceCodeAction>();
        var offeredApply = false;

        foreach (var item in drift.Where(one => one.Line >= firstLine && one.Line <= lastLine))
        {
            var lineStart = OffsetOfLine(source, item.Line);
            var lineEnd = lineStart + LineLength(source, item.Line);

            switch (item.Kind)
            {
                case DriftKind.AnnotationNotApplied when !offeredApply:
                    offeredApply = true;
                    actions.Add(
                        new SurfaceCodeAction(
                            $"Apply annotations to {module}'s attributes now",
                            IsPreferred: true,
                            item.Code,
                            lineStart,
                            lineEnd,
                            [],
                            "applyAttributes",
                            [module, display]
                        )
                    );
                    break;

                case DriftKind.AttributeNotAnnotated when item.Annotation is { } kind:
                    {
                        var argument = ArgumentFor(item, projectId, module);
                        var annotation = new Annotation(kind, item.Line, argument, item.Target, item.Line);
                        actions.Add(
                            new SurfaceCodeAction(
                                $"Add {annotation.Canonical} above",
                                IsPreferred: true,
                                item.Code,
                                lineStart,
                                lineEnd,
                                [new SurfaceTextEdit(lineStart, lineStart, annotation.Canonical + "\r\n")]
                            )
                        );
                        actions.Add(
                            new SurfaceCodeAction(
                                $"Remove {AttributeDrift.AttributeName(kind)} from {item.Target ?? module}",
                                IsPreferred: false,
                                item.Code,
                                lineStart,
                                lineEnd,
                                [],
                                "removeAttribute",
                                [
                                    module,
                                    display,
                                    kind.ToString(),
                                    item.Target,
                                    item.Occurrence.ToString()
                                ]
                            )
                        );
                        break;
                    }
            }
        }

        return [.. actions];
    }

    /// <summary>
    /// The fix a class used as a value offers, from the finding that reports it. `Registry.Lookup`
    /// is "Variable not defined" until Registry is predeclared, and the cure is in ANOTHER module:
    /// an annotation in the class, then the write. Offered when the engine reports an undeclared
    /// name over the span and the name is a class of the project that is not predeclared - as
    /// the apply when the class already says '@PredeclaredId, as add-and-apply when it does not.
    /// Worker thread: it reads the caches the pass filled and the saved package, nothing of COM.
    /// </summary>
    private SurfaceCodeAction[] PredeclareCodeActions(
        string module,
        string? projectId,
        string source,
        int start,
        int end
    )
    {
        if (projectId is null)
        {
            return [];
        }

        // Short-circuit before building a full LineStarts array (which can hit LOH on huge modules).
        var findings = _findings;
        var hasCandidate = false;

        foreach (var one in findings)
        {
            if (
                string.Equals(one.Code, "undeclared-variable", StringComparison.Ordinal)
                && string.Equals(one.Module, module, StringComparison.OrdinalIgnoreCase)
                && (one.Project is null || string.Equals(one.Project, projectId, StringComparison.OrdinalIgnoreCase))
            )
            {
                hasCandidate = true;
                break;
            }
        }

        if (!hasCandidate)
        {
            return [];
        }

        var lineStarts = TextPositions.LineStarts(source);
        var (fromLine, fromColumn) = TextPositions.ToLineColumn(lineStarts, start);
        var (toLine, toColumn) = TextPositions.ToLineColumn(lineStarts, end);
        var finding = findings.FirstOrDefault(
            one => string.Equals(one.Code, "undeclared-variable", StringComparison.Ordinal)
                && string.Equals(one.Module, module, StringComparison.OrdinalIgnoreCase)
                && (one.Project is null || string.Equals(one.Project, projectId, StringComparison.OrdinalIgnoreCase))
                && !(one.EndLine < fromLine || (one.EndLine == fromLine && one.EndColumn < fromColumn))
                && !(one.StartLine > toLine || (one.StartLine == toLine && one.StartColumn > toColumn))
        );

        if (finding is null)
        {
            return [];
        }

        var nameStart = TextPositions.ToOffset(lineStarts, finding.StartLine, finding.StartColumn);
        var nameEnd = TextPositions.ToOffset(lineStarts, finding.EndLine, finding.EndColumn);

        if (nameEnd <= nameStart || nameEnd > source.Length)
        {
            return [];
        }

        var name = source[nameStart..nameEnd].Trim();

        if (name.Length == 0 || !name.All(c => char.IsLetterOrDigit(c) || c == '_'))
        {
            return [];
        }

        (string Kind, bool AnnotatedPredeclared) shape;

        lock (_annotationShapes)
        {
            if (!_annotationShapes.TryGetValue(projectId, out var shapes) || !shapes.TryGetValue(name, out shape))
            {
                return [];
            }
        }

        if (
            !string.Equals(shape.Kind, "class", StringComparison.OrdinalIgnoreCase)
                || SavedModules.For(projectId)?.PredeclaredIdOf(name)
            == true
        )
        {
            return [];
        }

        var display = DisplayFromProjectId(projectId);
        return shape.AnnotatedPredeclared
            ?
            [
                new SurfaceCodeAction(
                    $"Apply {name}'s annotations to its attributes now (it says '@PredeclaredId)",
                    IsPreferred: true,
                    finding.Code,
                    nameStart,
                    nameEnd,
                    [],
                    "applyAttributes",
                    [name, display]
                )
            ]
            :
            [
                new SurfaceCodeAction(
                    $"Make {name} a predeclared class: add '@PredeclaredId and apply it now",
                    IsPreferred: true,
                    finding.Code,
                    nameStart,
                    nameEnd,
                    [],
                    "predeclareClass",
                    [name, display]
                )
            ];
    }

    /// <summary>The text the missing annotation should carry: the attribute's current value.</summary>
    private static string? ArgumentFor(DriftItem item, string projectId, string module)
    {
        if (item.Annotation is not { } kind || !AttributeAnnotations.NeedsArgument(kind))
        {
            return null;
        }

        var actual = SavedModules
            .For(projectId)
            ?.AttributesOf(module);
        return kind switch
        {
            AnnotationKind.ModuleDescription => actual?.Description,
            AnnotationKind.Description => actual?.Member(item.Target ?? string.Empty).Description,
            AnnotationKind.ExcelHotkey => actual?.Member(item.Target ?? string.Empty).Hotkey,
            _ => actual?.VariableDescriptions.TryGetValue(item.Target ?? string.Empty, out var text) == true
                ? text
                : null
        }
            ?? string.Empty;
    }

    /// <summary>
    /// What an annotation under the caret writes, and what the module carries now, or null when
    /// the offset is not on one of our annotations.
    /// </summary>
    private static SurfaceHoverPayload? AttributeHover(string module, string? projectId, string source, int offset)
    {
        if (source.Length == 0)
        {
            return null;
        }

        // Fast O(line-length) check on the hovered line before scanning the full prefix for line numbers.
        var clamped = Math.Clamp(offset, 0, source.Length);
        var lineStart = clamped > 0 ? source.LastIndexOf('\n', clamped - 1) + 1 : 0;
        var lineEnd = source.IndexOf('\n', lineStart);

        if (lineEnd < 0)
        {
            lineEnd = source.Length;
        }

        if (lineEnd > lineStart && source[lineEnd - 1] == '\r')
        {
            lineEnd--;
        }

        // Only a comment holding an at-sign can be one of ours, and that is decided from the one
        // line before the whole module is read for its annotations on every hover.
        var lineText = source
            .AsSpan(lineStart, lineEnd - lineStart)
            .TrimStart();

        if (lineText.Length == 0 || lineText[0] != '\'' || lineText.IndexOf('@') < 0)
        {
            return null;
        }

        var line = LineOfOffset(source, clamped);

        var annotations = AttributeAnnotations.Read(source);
        var annotation = annotations.Annotations.FirstOrDefault(one => one.Line == line);

        if (annotation is null)
        {
            return null;
        }

        var attribute = AttributeDrift.AttributeName(annotation.Kind);
        var owner = annotation.Target is null ? string.Empty : $"{annotation.Target}.";
        var writes = annotation.Kind switch
        {
            AnnotationKind.PredeclaredId or AnnotationKind.Exposed => $"Attribute {attribute} = True",
            AnnotationKind.DefaultMember => $"Attribute {owner}{attribute} = 0",
            AnnotationKind.Enumerator => $"Attribute {owner}{attribute} = -4",
            AnnotationKind.ExcelHotkey =>
                $"Attribute {owner}{attribute} = {ModuleAttributes.Literal(ModuleAttributes.InvokeFuncFor(annotation.Argument ?? string.Empty))}",
            _ => $"Attribute {owner}{attribute} = {ModuleAttributes.Literal(annotation.Argument ?? string.Empty)}"
        };

        var saved = projectId is null ? null : SavedModules.For(projectId);
        var actual = saved?.Knows(module) == true ? saved.AttributesOf(module) : null;
        string now;

        if (actual is null)
        {
            now = "The saved file does not carry this module's attributes yet; save it, or apply the annotations.";
        }

        else
        {
            var member = actual.Member(annotation.Target ?? string.Empty);
            var value = annotation.Kind switch
            {
                AnnotationKind.ModuleDescription => actual.Description is null
                    ? null
                    : ModuleAttributes.Literal(actual.Description),
                AnnotationKind.PredeclaredId => actual.PredeclaredId?.ToString(),
                AnnotationKind.Exposed => actual.Exposed?.ToString(),
                AnnotationKind.Description => member.Description is null
                    ? null
                    : ModuleAttributes.Literal(member.Description),
                AnnotationKind.DefaultMember or AnnotationKind.Enumerator => member.UserMemId?.ToString(),
                AnnotationKind.ExcelHotkey => member.Hotkey is null
                    ? null
                    : ModuleAttributes.Literal(ModuleAttributes.InvokeFuncFor(member.Hotkey)),
                _ => actual.VariableDescriptions.TryGetValue(annotation.Target ?? string.Empty, out var text)
                    ? ModuleAttributes.Literal(text)
                    : null
            };
            now = value is null
                ? $"The module has no {attribute}{(annotation.Target is null ? string.Empty : $" on {annotation.Target}")} yet."
                : $"The module has {attribute} = {value}.";
        }

        var documentation = annotation.Kind switch
        {
            AnnotationKind.PredeclaredId =>
                "A class with a default instance: its own name is an object, so `Registry.Lookup` works without New.",
            AnnotationKind.Exposed => "A class other projects can see and create.",
            AnnotationKind.DefaultMember =>
                "The member VBA calls when the object is used without one: `bag(1)` means `bag.Item(1)`.",
            AnnotationKind.Enumerator => "The member For Each walks; conventionally `NewEnum` returning IUnknown.",
            AnnotationKind.ExcelHotkey =>
                "An Excel macro shortcut: a lower-case letter is Ctrl+letter, an upper-case one Ctrl+Shift+letter.",
            AnnotationKind.VariableDescription =>
                "The description the Object Browser shows for a module-level variable.",
            _ => "The description the Object Browser and IntelliSense show."
        };

        return new SurfaceHoverPayload(
            annotation.Canonical,
            [
                $"Writes {writes}",
                now
            ],
            documentation,
            lineStart,
            lineStart + LineLength(source, line)
        );
    }

    /// <summary>The page chose a fix or a menu item the host performs.</summary>
    private void OnHostActionRequested(string command, string?[] arguments)
    {
        using var activityScope = HostActivity.Enter("hostAction", command);

        string? Arg(int at) => at < arguments.Length ? arguments[at] : null;

        switch (command)
        {
            case "toggleLocal":
                {
                    if (
                        _inBreak
                        && int.TryParse(Arg(0), out var index)
                        && Arg(1) is { Length: > 0 } expression
                        && int.TryParse(Arg(2), out var depth)
                    )
                    {
                        ToggleLocalFromPanel(index, expression, depth, Arg(3));
                    }

                    break;
                }

            case "toggleWatch":
                {
                    if (
                        _inBreak
                        && int.TryParse(Arg(0), out var index)
                        && Arg(1) is { Length: > 0 } expression
                        && int.TryParse(Arg(2), out var depth)
                    )
                    {
                        int? rootOrdinal = int.TryParse(Arg(4), out var parsedRoot) ? parsedRoot : null;
                        ToggleWatchFromPanel(index, expression, depth, Arg(3), rootOrdinal);
                    }

                    break;
                }

            case "editWatchRow":
                {
                    if (int.TryParse(Arg(0), out var editIndex) && Arg(1) is { Length: > 0 } editExpression)
                    {
                        EditWatchFromPanel(editIndex, editExpression, Arg(2));
                    }

                    else
                    {
                        RunCommand("editWatch", null);
                    }

                    break;
                }

            case "deleteWatchRow":
                {
                    if (int.TryParse(Arg(0), out var deleteIndex) && Arg(1) is { Length: > 0 } deleteExpression)
                    {
                        DeleteWatchFromPanel(deleteIndex, deleteExpression, Arg(2));
                    }

                    break;
                }

            case "applyAttributes":
                {
                    var refused = ApplyAttributes(Arg(0) ?? string.Empty, Arg(1), out var changes, out var skipped);
                    _editorSurface?.Notify(refused ?? AppliedNotice(Arg(0) ?? string.Empty, changes, skipped));
                    break;
                }

            case "removeAttribute":
                {
                    if (!Enum.TryParse<AnnotationKind>(Arg(2), ignoreCase: true, out var kind))
                    {
                        _editorSurface?.Notify($"'{Arg(2)}' is not a known attribute annotation.");
                        break;
                    }

                    var occurrence = int.TryParse(Arg(4), out var parsed) ? parsed : 0;
                    var refused = RemoveAttribute(
                        Arg(0) ?? string.Empty,
                        Arg(1),
                        kind,
                        Arg(3),
                        occurrence,
                        out var changes
                    );
                    _editorSurface?.Notify(
                        refused
                            ?? (changes.Count == 0
                                ? $"{Arg(0)} did not carry that attribute."
                                : $"Removed from {Arg(0)}: {string.Join("; ", changes)}. Save the file to keep it.")
                    );
                    break;
                }

            case "predeclareClass":
                {
                    var refused = PredeclareClass(Arg(0) ?? string.Empty, Arg(1));
                    _editorSurface?.Notify(
                        refused
                            ?? $"{Arg(0)} is a predeclared class now: '@PredeclaredId added and applied. Save the file to keep it."
                    );
                    break;
                }

            // Not an attribute action, and it is here because this is the one dispatcher the
            // page's host-performed fixes arrive at; the work itself is in
            // AddInSession.References.cs. The engine names this one (missing-library-reference),
            // where the three above are the add-in's own findings.
            case "addLibraryReference":
                {
                    var refused = AddLibraryReference(
                        Arg(0) ?? string.Empty,
                        Arg(1) ?? Arg(0) ?? string.Empty,
                        Arg(2) ?? string.Empty,
                        Arg(3),
                        out var added
                    );
                    _editorSurface?.Notify(refused ?? AddedReferenceNotice(Arg(1) ?? Arg(0) ?? "The library", added));
                    break;
                }

            default:
                Log.Warn($"hostAction: '{command}' is not an action this host performs");
                _editorSurface?.Notify($"'{command}' is not a known command.");
                break;
        }
    }

    private static string AppliedNotice(
        string module,
        IReadOnlyList<AttributeChange> changes,
        IReadOnlyList<string> skipped
    )
    {
        var said = changes.Count == 0
            ? $"{module}'s attributes already match its annotations."
            : $"Applied to {module}: {string.Join("; ", changes)}. Save the file to keep it.";
        return skipped.Count == 0 ? said : $"{said} Skipped: {string.Join(" ", skipped)}";
    }

    /// <summary>
    /// Writes a module's annotations into its attributes. Answers the refusal, or null when the
    /// module was rewritten (or already matched). Host thread.
    /// </summary>
    private string? ApplyAttributes(
        string module,
        string? projectDisplay,
        out IReadOnlyList<AttributeChange> changes,
        out IReadOnlyList<string> skipped,
        bool settle = true
    )
    {
        changes = [];
        skipped = [];
        return Reimport(
            module,
            projectDisplay,
            "apply",
            (exported, source) =>
            {
                var annotations = AttributeAnnotations.Read(source);

                if (annotations.Annotations.Count == 0)
                {
                    return (
                        null,
                        $"{module} carries no attribute annotations. Add one - '@PredeclaredId, '@Description(\"...\") and the rest - above the module's first procedure or above a member, then apply."
                    );
                }

                return (AttributeRewriter.Apply(exported, annotations), null);
            },
            out changes,
            out skipped,
            settle
        );
    }

    /// <summary>
    /// Puts '@PredeclaredId at the top of a class's code and applies it, for the fix offered where
    /// the class is used as a value. Host thread. Answers the refusal, or null.
    /// </summary>
    private string? PredeclareClass(string className, string? projectDisplay)
    {
        _editorSurface?.FlushEdits();
        var projectId = ProjectIdFromDisplay(projectDisplay);
        string? owner;
        int type;
        string source;

        using (var component = FindComponent(className, projectId, out var foundIn))
        {
            if (component is null)
            {
                return $"There is no module named {className}"
                    + (projectDisplay is null ? "." : $" in {projectDisplay}.");
            }

            type = component.GetInt32("Type");
            owner = foundIn ?? projectId;
            var predeclareDisplay = projectDisplay ?? DisplayFromProjectId(owner);
            source = _editorSurface?.TryGetPendingDocText(className, predeclareDisplay, out var pendingPredeclare)
                == true
                ? pendingPredeclare
                : ProjectReader.ReadSource(component) ?? string.Empty;
        }

        if (type != ClassModuleType)
        {
            return $"{className} is not a class module, and only a class can be predeclared.";
        }

        if (ProjectModeOf(owner) != DesignMode)
        {
            return $"The project is stopped in the debugger, so {className} was not touched: re-importing a module would reset it and lose the run. Press Reset and try again.";
        }

        if (
            !AttributeAnnotations
                .Read(source)
                .Annotations.Any(one => one.Kind == AnnotationKind.PredeclaredId)
        )
        {
            // The module's own line ending, so the one added line is like the rest.
            var newline = source.Contains('\n') && !source.Contains("\r\n", StringComparison.Ordinal) ? "\n" : "\r\n";
            var refusedWrite = WriteModule(className, "'@PredeclaredId" + newline + source, owner, hostRewrite: true);

            if (refusedWrite is not null)
            {
                return refusedWrite;
            }
        }

        return ApplyAttributes(className, projectDisplay ?? DisplayFromProjectId(owner), out _, out _);
    }

    /// <summary>Takes one managed attribute off a module, a member or a variable. Host thread.</summary>
    private string? RemoveAttribute(
        string module,
        string? projectDisplay,
        AnnotationKind kind,
        string? target,
        int occurrence,
        out IReadOnlyList<AttributeChange> changes
    )
    {
        var refused = Reimport(
            module,
            projectDisplay,
            "remove",
            (exported, _) => (AttributeRewriter.Remove(exported, kind, target, occurrence), null),
            out changes,
            out _
        );
        return refused;
    }

    /// <summary>
    /// The export, rewrite and import that every attribute write goes through. <paramref name="rewrite"/>
    /// answers the rewritten export or a refusal. Answers the refusal, or null. With
    /// <paramref name="settle"/> off the tree is not republished and the analyzer not re-run
    /// afterwards; a caller writing several modules in a row does both once at the end.
    /// </summary>
    private string? Reimport(
        string module,
        string? projectDisplay,
        string verb,
        Func<string, string, (RewriteResult? Result, string? Refused)> rewrite,
        out IReadOnlyList<AttributeChange> changes,
        out IReadOnlyList<string> skipped,
        bool settle = true
    )
    {
        changes = [];
        skipped = [];

        if (string.IsNullOrWhiteSpace(module))
        {
            return "No module was named.";
        }

        if (ProjectModeNow() != DesignMode)
        {
            return $"The project is stopped in the debugger, so {module} was not touched: re-importing a module would reset it and lose the run. Press Reset and try again.";
        }

        var projectId = ProjectIdFromDisplay(projectDisplay);
        using var component = FindComponent(module, projectId, out var foundIn);

        if (component is null)
        {
            return $"There is no module named {module}" + (projectDisplay is null ? "." : $" in {projectDisplay}.");
        }

        var type = component.GetInt32("Type");

        if (type is not (StandardModuleType or ClassModuleType or UserFormModuleType))
        {
            return $"{module} is a document module. The editor only takes attributes through an import, and a document module cannot be imported, so its annotations cannot be applied.";
        }

        var owner = foundIn ?? projectId;
        var display = DisplayFromProjectId(owner);
        using var components = component.GetObject("Collection");
        using var project = components?.GetObject("Parent");

        if (project is null || components is null)
        {
            return $"{module}'s project would not open its component list.";
        }

        // The page's typing reaches the module before the module is exported, or the export would
        // carry text the developer no longer has.
        _editorSurface?.FlushEdits();
        var source = ProjectReader.ReadSource(component) ?? string.Empty;

        var ext = type switch
        {
            ClassModuleType => ".cls",
            UserFormModuleType => ".frm",
            _ => ".bas"
        };
        var staging = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"xlide-attributes-{Guid.NewGuid():N}");
        Directory.CreateDirectory(staging);
        var temporary = System.IO.Path.Combine(staging, $"{module}{ext}");

        // The editor writes and reads the file in the system's ANSI page. Read as Latin-1 a
        // description past ASCII never matched the live module, and one written that way went in
        // as question marks.
        var ansi = AnsiText.For((int)Interop.Win32.GetACP());

        // While the component is out and the file is its only copy, the file is not deleted
        // whatever else goes wrong; it is named to the developer instead.
        var removed = false;
        var keep = false;

        try
        {
            component.Invoke("Export", temporary);
            var exported = File.ReadAllText(temporary, ansi);

            var (result, refused) = rewrite(exported, source);

            if (refused is not null || result is null)
            {
                return refused ?? "nothing to write";
            }

            changes = result.Changes;
            skipped = result.Skipped;
            var applied = ModuleAttributes.Read(result.Text);
            var savedPath = ProjectReader.SavedPathOf(project);

            if (result.Changes.Count == 0)
            {
                // Already as annotated. The saved file may not know that yet - a module never
                // saved since its import - so the answer stands in until it does, and the
                // findings settle now rather than at the next save.
                SavedModules.Assert(savedPath, module, applied);
                RefreshAttributeDriftFor(owner, module, type, source);
                Log.Info($"attributes: {verb} on {module} changed nothing");
                return null;
            }

            File.WriteAllText(temporary, result.Text, ansi);

            // What the module had on the surface, to put back once the new one is in.
            var wasOpen = _editorSurface?.TextOf(module, display) is not null;
            var wasShown = string.Equals(_editorSurface?.Module, module, StringComparison.OrdinalIgnoreCase)
                && string.Equals(_shownProject, owner, StringComparison.OrdinalIgnoreCase);
            var shownBefore = _editorSurface?.Module;
            var shownProjectBefore = DisplayFromProjectId(_shownProject);
            var shownLineBefore = _editorSurface?.CaretLine ?? 1;
            var shownColumnBefore = _editorSurface?.CaretColumn ?? 1;
            var caretLine = wasShown ? shownLineBefore : 1;
            var caretColumn = wasShown ? shownColumnBefore : 1;
            var breakpoints = BreakpointsFor(module, display).ToArray();

            foreach (var key in new[]
            {
                WrittenKey(module, display),
                WrittenKey(module, null)
            })
            {
                _breakpoints.Remove(key);
                _writtenModules.Remove(key);
            }

            if (_pendingBreakpointRestores.Count > 0)
            {
                var keepPending = _pendingBreakpointRestores
                    .Where(
                        entry =>
                            !(string.Equals(entry.Component, module, StringComparison.OrdinalIgnoreCase)
                                && string.Equals(entry.ProjectId, owner, StringComparison.OrdinalIgnoreCase))
                    )
                    .ToList();
                _pendingBreakpointRestores.Clear();

                foreach (var entry in keepPending)
                {
                    _pendingBreakpointRestores.Enqueue(entry);
                }
            }

            _deferredBreakpointRestores.RemoveAll(
                entry => string.Equals(entry.Component, module, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(entry.ProjectId, owner, StringComparison.OrdinalIgnoreCase)
            );

            if (_pendingUserBreakpointToggles.Count > 0)
            {
                var keepToggles = _pendingUserBreakpointToggles
                    .Where(
                        entry =>
                            !(string.Equals(entry.Component, module, StringComparison.OrdinalIgnoreCase)
                                && string.Equals(entry.ProjectId, owner, StringComparison.OrdinalIgnoreCase))
                    )
                    .ToList();
                _pendingUserBreakpointToggles.Clear();

                foreach (var entry in keepToggles)
                {
                    _pendingUserBreakpointToggles.Enqueue(entry);
                }
            }

            _editorSurface?.DiscardEdits(module, display);

            // THE PANE TRACKER IS HELD from the remove until the module is back on the surface:
            // the editor pumps messages inside Remove and Import, and the tracker's refresh,
            // running then, read the panes and the components out of an editor mid-change
            // (CodePaneTracker.Hold). Released any earlier, the replay followed whatever pane was
            // left and published the strip without the module, so the page closed its tab and
            // the GoTo below reopened it at the end of the strip with its caret at line one.
            string roundTrip;

            using (HoldCodePanes())
            {
                components.InvokeWithObject("Remove", component);
                removed = true;

                try
                {
                    components.Invoke("Import", temporary);
                }

                catch (Exception ex)
                {
                    // THE MODULE IS OUT AND THE FILE IS ITS ONLY COPY. The export as it came goes
                    // back in before anything is said; if that fails too the outer catch keeps the
                    // file and names it.
                    Log.Warn(
                        $"attributes: the editor refused the rewritten {module} ({ex.GetType().Name}: {ex.Message}); putting the original back"
                    );
                    File.WriteAllText(temporary, exported, ansi);
                    components.Invoke("Import", temporary);
                    removed = false;

                    if (breakpoints.Length > 0)
                    {
                        var key = WrittenKey(module, display);
                        _breakpoints[key] = new BreakpointRecord(module, display, [.. breakpoints]);
                    }

                    if (wasShown)
                    {
                        GoTo(module, caretLine, caretColumn, display);

                        if (breakpoints.Length > 0)
                        {
                            foreach (var line in breakpoints.OrderBy(line => line))
                            {
                                _pendingBreakpointRestores.Enqueue((module, owner, line));
                            }

                            PublishBreakpoints();
                            UpdatePolling();
                        }
                    }

                    else
                    {
                        if (wasOpen)
                        {
                            GoTo(module, caretLine, caretColumn, display);

                            if (shownBefore is not null)
                            {
                                GoTo(shownBefore, shownLineBefore, shownColumnBefore, shownProjectBefore);
                            }
                        }

                        if (breakpoints.Length > 0)
                        {
                            _deferredBreakpointRestores.RemoveAll(
                                entry => string.Equals(entry.Component, module, StringComparison.OrdinalIgnoreCase)
                                    && string.Equals(entry.ProjectId, owner, StringComparison.OrdinalIgnoreCase)
                            );

                            foreach (var line in breakpoints.OrderBy(line => line))
                            {
                                _deferredBreakpointRestores.Add((module, owner, line));
                            }
                        }
                    }

                    ComponentsChanged();
                    return $"{module} could not take its attributes ({ex.Message}). Its code was put back as it was.";
                }

                removed = false;
                Sync.ModuleSyncService.InvalidateExportedHeaders(owner, module);

                using var imported = FindComponent(module, owner, out _);

                if (imported is null)
                {
                    keep = true;
                    Log.Warn($"attributes: the editor imported {module} but no module of that name came back");
                    ComponentsChanged();
                    return $"{module} was exported and removed, but the import did not bring it back under its name. Its text is in {temporary}.";
                }

                if (type == UserFormModuleType)
                {
                    FormDesignService.KeepDesignerDown(imported);
                }

                roundTrip = ProjectReader.ReadSource(imported) ?? string.Empty;

                if (!ModuleSync.SameText(ModuleSync.CodeWithoutHeader(roundTrip), ModuleSync.CodeWithoutHeader(source)))
                {
                    Log.Warn($"attributes: {module} came back from the import with different code");
                }

                SavedModules.Assert(savedPath, module, applied);
                Log.Info($"attributes: {verb} on {module}: {string.Join("; ", result.Changes)}");

                // THE MODULE NEVER LEAVES THE SURFACE. Its pane went with the old component; it is
                // opened again HERE, before the tree and the tab strip are republished, so both
                // lists still hold the module when they are drawn and nothing flickers out and
                // back in. Native breakpoints went with the removed component; restore them through
                // the per-tick queue (never synchronously in one pump turn before GoTo, or posted
                // toggles land on the wrong line or the wrong module).
                if (breakpoints.Length > 0)
                {
                    var key = WrittenKey(module, display);
                    _breakpoints[key] = new BreakpointRecord(module, display, [.. breakpoints]);
                }

                if (wasShown)
                {
                    GoTo(module, caretLine, caretColumn, display);

                    if (breakpoints.Length > 0)
                    {
                        if (_inBreak)
                        {
                            var putBackColumn = caretColumn;
                            using var putBackPane = FindCodePane(module, owner);

                            if (putBackPane is not null)
                            {
                                (putBackColumn, _) = ToVbeByteSelection(
                                    putBackPane,
                                    caretLine,
                                    caretColumn,
                                    caretLine,
                                    caretColumn
                                );
                            }

                            _selectionToPutBack = (module, caretLine, putBackColumn, caretLine, putBackColumn);
                        }

                        foreach (var line in breakpoints.OrderBy(line => line))
                        {
                            _pendingBreakpointRestores.Enqueue((module, owner, line));
                        }

                        PublishBreakpoints();
                        UpdatePolling();
                    }
                }

                else
                {
                    if (wasOpen)
                    {
                        GoTo(module, caretLine, caretColumn, display);

                        if (shownBefore is not null)
                        {
                            GoTo(shownBefore, shownLineBefore, shownColumnBefore, shownProjectBefore);
                        }
                    }

                    if (breakpoints.Length > 0)
                    {
                        _deferredBreakpointRestores.RemoveAll(
                            entry => string.Equals(entry.Component, module, StringComparison.OrdinalIgnoreCase)
                                && string.Equals(entry.ProjectId, owner, StringComparison.OrdinalIgnoreCase)
                        );

                        foreach (var line in breakpoints.OrderBy(line => line))
                        {
                            _deferredBreakpointRestores.Add((module, owner, line));
                        }
                    }
                }
            }

            if (settle)
            {
                ComponentsChanged();
            }

            RefreshAttributeDriftFor(owner, module, type, roundTrip);

            if (settle)
            {
                _analysis?.Reanalyse();
            }

            return null;
        }

        catch (Exception ex)
        {
            Log.Warn($"attributes: {verb} on {module} failed ({ex.GetType().Name}: {ex.Message})");
            ComponentsChanged();

            if (removed)
            {
                keep = true;
                return $"{module} could not be rewritten ({ex.Message}), and the editor would not take it back. Its text is in {temporary}.";
            }

            return $"{module} could not be rewritten: {ex.Message}";
        }

        finally
        {
            try
            {
                if (!keep && Directory.Exists(staging))
                {
                    Directory.Delete(staging, recursive: true);
                }
            }

            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // A temp folder that would not go is not worth failing the developer over.
            }
        }
    }

    /// <summary>
    /// Writes the annotations of every module of one workbook whose attributes do not yet match,
    /// before a save. Only modules with drift of that kind are touched; a refusal is said and the
    /// save goes on regardless, because a save the developer asked for is not something an
    /// attribute may hold up. The project is named because a commit saves the project it was
    /// asked about, which need not be the shown one.
    /// </summary>
    private void ApplyAnnotationsBeforeSave(string? projectId)
    {
        if (projectId is null)
        {
            return;
        }

        // THE DRIFT CACHE IS AS OLD AS THE LAST PASS, and a save can come inside the typing
        // pause that defers the next one, so every document open on the surface is read again
        // from the text it holds - the text the developer is looking at - before the pending
        // set is drawn up. Closed modules cannot have moved since their pass.
        if (_editorSurface is { } surface)
        {
            surface.FlushEdits();
            var shownDisplay = DisplayFromProjectId(projectId);

            foreach (var (module, project, _) in surface
                .PendingDocuments()
                .Concat(
                    surface.OpenDocuments.Select(
                        d => (d.Module, d.Project, Text: surface.TextOf(d.Module, d.Project) ?? string.Empty)
                    )
                )
                .DistinctBy(d => $"{(d.Project ?? string.Empty).ToLowerInvariant()}\0{d.Module.ToLowerInvariant()}"))
            {
                if (project is not null && !string.Equals(project, shownDisplay, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var text = surface.TextOf(module, project);
                using var component = text is null ? null : FindComponent(module, projectId, out _);

                if (component is not null)
                {
                    RefreshAttributeDriftFor(projectId, module, component.GetInt32("Type"), text!);
                }
            }
        }

        // Re-importing a module while stopped in Break Mode would reset the project and lose the
        // developer's debug run; leave attribute re-import for Design Mode while letting the
        // workbook save proceed cleanly without a spurious refusal toast (#607).
        if (ProjectModeOf(projectId) != DesignMode)
        {
            Log.Verbose($"attributes: skipping apply-before-save for {projectId} while stopped in debugger");
            return;
        }

        List<string> pending;

        lock (_attributeDrift)
        {
            if (
                (!_projectNames.IsEmpty && !_projectNames.ContainsKey(projectId))
                || IsProjectIgnored(
                    projectId,
                    DisplayFromProjectId(projectId),
                    _projectVbaNames.GetValueOrDefault(projectId)
                )
            )
            {
                return;
            }

            var prefix = DriftKey(projectId, string.Empty);
            pending =
            [
                .. _attributeDrift
                    .Where(
                        pair => pair.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
                            && pair.Value.Any(item => item.Kind == DriftKind.AnnotationNotApplied)
                    )
                    .Select(pair => pair.Key[prefix.Length..])
            ];
        }

        if (pending.Count == 0)
        {
            return;
        }

        ApplyAnnotationsTo(projectId, pending, "before saving");
    }

    /// <summary>The same, for modules a sync import just created or rewrote from files.</summary>
    private void ApplyAnnotationsAfterImport(string? projectId, IReadOnlyList<string> modules)
    {
        if (projectId is null || modules.Count == 0 || !_settings.ApplyAttributesOnSave)
        {
            return;
        }

        // The drift cache may not have seen the imported text yet; each module is read now.
        var saved = SavedModules.For(projectId);
        var pending = new List<string>();

        foreach (var module in modules)
        {
            using var component = FindComponent(module, projectId, out _);

            if (component is null)
            {
                continue;
            }

            var type = component.GetInt32("Type");

            if (type is not (StandardModuleType or ClassModuleType or UserFormModuleType))
            {
                continue;
            }

            var source = ProjectReader.ReadSource(component) ?? string.Empty;

            if (
                DriftFor(saved, module, ProjectReader.TypeName(type), source).Any(
                    item => item.Kind == DriftKind.AnnotationNotApplied
                )
            )
            {
                pending.Add(module);
            }
        }

        ApplyAnnotationsTo(projectId, pending, "after the import");
    }

    private void ApplyAnnotationsTo(string projectId, List<string> modules, string when)
    {
        if (modules.Count == 0)
        {
            return;
        }

        var display = DisplayFromProjectId(projectId);
        var written = new List<string>();
        var refusals = new List<string>();

        foreach (var module in modules)
        {
            var refused = ApplyAttributes(module, display, out var changes, out _, settle: false);

            if (refused is not null)
            {
                refusals.Add($"{module}: {refused}");
            }

            else if (changes.Count > 0)
            {
                written.Add($"{module} ({changes.Count})");
            }
        }

        if (written.Count > 0)
        {
            // One republish and one pass for the lot, rather than one of each per module.
            ComponentsChanged();
            _analysis?.Reanalyse();
            Log.Info($"attributes: {when}, wrote annotations into {string.Join(", ", written)}");
            _editorSurface?.Notify($"Annotations written into {string.Join(", ", written)} {when}.");
        }

        if (refusals.Count > 0)
        {
            Log.Warn($"attributes: {when}, refused: {string.Join(" | ", refusals)}");
            _editorSurface?.Notify($"Annotations not written {when}: {string.Join(" ", refusals)}");
        }
    }

    /// <summary>Recomputes one module's drift now, so the findings do not wait for the next pass.</summary>
    private void RefreshAttributeDriftFor(string? projectId, string module, int type, string source)
    {
        if (projectId is null)
        {
            return;
        }

        var kind = ProjectReader.TypeName(type);
        var drift = DriftFor(SavedModules.For(projectId), module, kind, source);

        lock (_attributeDrift)
        {
            _attributeDrift[DriftKey(projectId, module)] = drift;
        }

        lock (_attributeFindings)
        {
            var held = _attributeFindings.TryGetValue(projectId, out var list) ? list : [];
            var rebuilt = new List<Finding>(
                held.Where(finding => !string.Equals(finding.Module, module, StringComparison.OrdinalIgnoreCase))
            );

            foreach (var item in drift)
            {
                if (FindingOf(item, module, source, projectId) is { } finding)
                {
                    rebuilt.Add(finding);
                }
            }

            _attributeFindings[projectId] = rebuilt;
        }

        PublishFindingsToSurface();
        PublishMarkersToSurface(module);
    }

    /// <summary>
    /// The module's annotations, its saved attributes and the drift between them, for the api's
    /// attributes route. Reads the module through the object model, so it needs no pass to have run.
    /// </summary>
    private DebugAttributesReply? DescribeAttributes(string module, string? projectDisplay, out string? refused)
    {
        refused = null;
        var projectId = ProjectIdFromDisplay(projectDisplay);
        using var component = FindComponent(module, projectId, out var foundIn);

        if (component is null)
        {
            refused = $"There is no module named {module}" + (projectDisplay is null ? "." : $" in {projectDisplay}.");
            return null;
        }

        var owner = foundIn ?? projectId ?? string.Empty;
        var ownerDisplay = DisplayFromProjectId(owner);
        var type = component.GetInt32("Type");
        var kind = ProjectReader.TypeName(type);
        var source = _editorSurface?.TryGetPendingDocText(module, ownerDisplay, out var pendingAttrSource) == true
            ? pendingAttrSource
            : ProjectReader.ReadSource(component) ?? string.Empty;
        var annotations = AttributeAnnotations.Read(source);
        var saved = SavedModules.For(owner);
        var actual = saved?.Knows(module) == true ? saved.AttributesOf(module) : null;
        var drift = AttributeDrift.Between(source, annotations, actual, kind, module);

        return new DebugAttributesReply(
            module,
            DisplayFromProjectId(owner),
            kind,
            type is StandardModuleType or ClassModuleType or UserFormModuleType,
            actual is not null,
            SavedModules.AssertedFor(owner, module) is not null,
            [
                .. annotations.Annotations.Select(
                    one => new DebugAnnotationRow(
                        one.Kind.ToString(),
                        one.Line,
                        one.Argument,
                        one.Target,
                        one.TargetLine,
                        one.Canonical
                    )
                )
            ],
            [.. annotations.Problems.Select(one => new DebugAnnotationProblemRow(one.Line, one.Message))],
            actual is null
                ? null
                : new DebugAttributeSetRow(
                    actual.Description,
                    actual.PredeclaredId,
                    actual.Exposed,
                    [
                        .. actual.Members.Select(
                            pair => new DebugMemberAttributesRow(
                                pair.Key,
                                pair.Value.Description,
                                pair.Value.UserMemId,
                                pair.Value.Hotkey
                            )
                        )
                    ],
                    [
                        .. actual.VariableDescriptions.Select(
                            pair => new DebugVariableDescriptionRow(pair.Key, pair.Value)
                        )
                    ]
                ),
            [
                .. drift.Select(
                    one => new DebugDriftRow(
                        one.Code,
                        one.Severity,
                        one.Line,
                        one.Message,
                        one.Annotation?.ToString(),
                        one.Target,
                        one.Occurrence
                    )
                )
            ]
        );
    }
}
