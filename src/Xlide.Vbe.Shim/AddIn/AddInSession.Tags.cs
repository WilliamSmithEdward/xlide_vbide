using System.Text;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Vba;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;

namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// Project-wide structured comment tags (<c>'TODO</c>, <c>'BUG</c>, <c>'FIXME</c>,
/// <c>'NOTE</c>, <c>'HACK</c>, <c>'TAG</c>, with optional <c>|Category|Subcategory</c>)
/// backing the dockable Tags pane (#352).
///
/// Mirrors the two-source caching pattern used by folders and tests: the analysis pass hands
/// every module's text to <see cref="RememberTags"/> on its worker thread at zero extra COM
/// cost, live edits update the open module on the typing cadence via <see cref="NoteTypedTags"/>,
/// and an explicit request or refresh walks open projects on the host thread via
/// <see cref="ReadProjectTags"/>.
/// </summary>
internal sealed partial class AddInSession
{
    private sealed class ProjectTagCache(string displayName, string? projectName = null)
    {
        public string DisplayName { get; set; } = displayName;
        public string? ProjectName { get; set; } = projectName;
        public Dictionary<string, IReadOnlyList<CodeTag>> Modules { get; } = new(StringComparer.OrdinalIgnoreCase);
    }

    private readonly Dictionary<string, ProjectTagCache> _tagsSeen = new(StringComparer.OrdinalIgnoreCase);
    private bool _tagsWalked;
    private string? _lastTagsFingerprint;

    private static bool ShouldSkipTagsModule(string moduleName) =>
        string.IsNullOrEmpty(moduleName)
            || string.Equals(moduleName, TestRunService.AssertModuleName, StringComparison.OrdinalIgnoreCase)
            || TestRunService.IsGeneratedModule(moduleName);

    private void AdoptTagsProjectRename(string oldId, string newId, string newDisplay)
    {
        if (string.Equals(oldId, newId, StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        lock (_tagsSeen)
        {
            if (_tagsSeen.Remove(oldId, out var project))
            {
                if (!string.IsNullOrWhiteSpace(newDisplay))
                {
                    project.DisplayName = newDisplay;
                }

                _tagsSeen[newId] = project;
            }
        }
    }

    /// <summary>
    /// Updates cached tags for one project from an analysis snapshot on the worker thread and
    /// hops to the host thread to repaint the Tags pane only when the composed result changed.
    /// </summary>
    private void RememberTags(string projectId, IReadOnlyList<EngineModule> modules)
    {
        var display = DisplayFromProjectId(projectId) ?? System.IO.Path.GetFileName(projectId);

        var moduleMap = new Dictionary<string, IReadOnlyList<CodeTag>>(StringComparer.OrdinalIgnoreCase);

        foreach (var module in modules)
        {
            if (ShouldSkipTagsModule(module.ModuleName))
            {
                continue;
            }

            var scanned = CodeTags.Scan(module.Source);

            if (scanned.Count > 0)
            {
                moduleMap[module.ModuleName] = scanned;
            }
        }

        SurfaceCodeTag[]? toPublish = null;
        string? publishedFingerprint = null;

        lock (_tagsSeen)
        {
            var vbaName = _projectVbaNames.GetValueOrDefault(projectId);

            if (!_tagsSeen.TryGetValue(projectId, out var project))
            {
                project = new ProjectTagCache(display) { ProjectName = vbaName };
                _tagsSeen[projectId] = project;
            }

            else
            {
                if (!string.IsNullOrWhiteSpace(display))
                {
                    project.DisplayName = display;
                }

                if (!string.IsNullOrWhiteSpace(vbaName))
                {
                    project.ProjectName = vbaName;
                }
            }

            project.Modules.Clear();

            foreach (var entry in moduleMap)
            {
                project.Modules[entry.Key] = entry.Value;
            }

            var composed = ComposeTagsLocked();
            var fingerprint = TagsFingerprintOf(composed);

            if (!string.Equals(fingerprint, _lastTagsFingerprint, StringComparison.Ordinal))
            {
                _lastTagsFingerprint = fingerprint;
                publishedFingerprint = fingerprint;
                toPublish = composed;
            }
        }

        if (toPublish is not null)
        {
            var payload = toPublish;
            var expectedFingerprint = publishedFingerprint;
            _editorSurface?.RunOnHostThread(() =>
            {
                lock (_tagsSeen)
                {
                    if (!string.Equals(_lastTagsFingerprint, expectedFingerprint, StringComparison.Ordinal))
                    {
                        return;
                    }
                }

                _editorSurface?.ShowTags(new SetTagsMessage("setTags", payload));
            });
        }
    }

    /// <summary>
    /// Updates one module's tags from the editor surface's typed text on the live-analysis
    /// cadence so edits appear in the Tags pane immediately without waiting for a full pass.
    /// </summary>
    private void NoteTypedTags(string? projectId, string module, string source)
    {
        if (string.IsNullOrEmpty(projectId) || ShouldSkipTagsModule(module))
        {
            return;
        }

        var scanned = CodeTags.Scan(source);
        var display = DisplayFromProjectId(projectId) ?? System.IO.Path.GetFileName(projectId);

        SurfaceCodeTag[]? toPublish = null;

        lock (_tagsSeen)
        {
            var vbaName = _projectVbaNames.GetValueOrDefault(projectId);

            if (!_tagsSeen.TryGetValue(projectId, out var project))
            {
                project = new ProjectTagCache(display) { ProjectName = vbaName };
                _tagsSeen[projectId] = project;
            }

            else
            {
                if (!string.IsNullOrWhiteSpace(display))
                {
                    project.DisplayName = display;
                }

                if (!string.IsNullOrWhiteSpace(vbaName))
                {
                    project.ProjectName = vbaName;
                }
            }

            project.Modules.TryGetValue(module, out var existing);

            if (SameTags(existing, scanned))
            {
                return;
            }

            if (scanned.Count > 0)
            {
                project.Modules[module] = scanned;
            }

            else
            {
                project.Modules.Remove(module);
            }

            var composed = ComposeTagsLocked();
            var fingerprint = TagsFingerprintOf(composed);

            if (!string.Equals(fingerprint, _lastTagsFingerprint, StringComparison.Ordinal))
            {
                _lastTagsFingerprint = fingerprint;
                toPublish = composed;
            }
        }

        if (toPublish is not null)
        {
            _editorSurface?.ShowTags(new SetTagsMessage("setTags", toPublish));
        }
    }

    /// <summary>
    /// Publishes tags to the surface on the host thread. Performs a fresh COM walk across open
    /// projects on first demand or when <paramref name="refresh"/> is true.
    /// </summary>
    private void PublishTags(bool refresh)
    {
        try
        {
            if (refresh || !_tagsWalked)
            {
                ReadProjectTags();
            }

            SurfaceCodeTag[] composed;

            lock (_tagsSeen)
            {
                composed = ComposeTagsLocked();
                _lastTagsFingerprint = TagsFingerprintOf(composed);
            }

            _editorSurface?.ShowTags(new SetTagsMessage("setTags", composed));
        }

        catch (Exception ex)
        {
            Log.Warn($"tags: could not publish tags, {ex.Message}");
        }
    }

    /// <summary>
    /// Re-sends cached tags to a freshly loaded or reloaded editor surface without performing a
    /// COM walk.
    /// </summary>
    private void PublishCachedTags()
    {
        SurfaceCodeTag[] composed;

        lock (_tagsSeen)
        {
            composed = ComposeTagsLocked();
            _lastTagsFingerprint = TagsFingerprintOf(composed);
        }

        _editorSurface?.ShowTags(new SetTagsMessage("setTags", composed));
    }

    /// <summary>
    /// Walks every open, unlocked, non-ignored VBA project on the host thread to populate
    /// <see cref="_tagsSeen"/>. Uses the active editor surface's live buffer for the shown module
    /// so an unsaved edit is never temporarily reverted by a refresh.
    /// </summary>
    private void ReadProjectTags()
    {
        var shownProject = _shownProject;
        var shownModule = _editorSurface?.Module;
        var shownText = _editorSurface?.Text;

        var scannedProjects = new Dictionary<string, ProjectTagCache>(StringComparer.OrdinalIgnoreCase);

        using var projects = _editor.GetObject("VBProjects");

        if (projects is null)
        {
            return;
        }

        var hadSkippedProject = false;
        var projectCount = projects.GetInt32("Count");

        for (var i = 1; i <= projectCount; i++)
        {
            using var project = projects!.GetItem(i);

            if (project is null)
            {
                continue;
            }

            try
            {
                var (id, ownDisplay) = ProjectReader.Identity(project);
                var projectName = project.GetString("Name");
                var display = DisplayFromProjectId(id) ?? ownDisplay;

                if (IsProjectIgnored(id, display, projectName) || ProjectReader.IsLocked(project))
                {
                    continue;
                }

                using var components = project.GetObject("VBComponents");

                if (components is null)
                {
                    continue;
                }

                var entry = new ProjectTagCache(display, projectName);
                var componentCount = components.GetInt32("Count");

                for (var j = 1; j <= componentCount; j++)
                {
                    using var component = components.GetItem(j);

                    if (component is null)
                    {
                        continue;
                    }

                    var moduleName = component.GetString("Name");

                    if (string.IsNullOrEmpty(moduleName) || ShouldSkipTagsModule(moduleName))
                    {
                        continue;
                    }

                    var useLiveText = shownText is not null
                        && !string.IsNullOrEmpty(shownModule)
                        && string.Equals(id, shownProject, StringComparison.OrdinalIgnoreCase)
                        && string.Equals(moduleName, shownModule, StringComparison.OrdinalIgnoreCase);

                    var source = _editorSurface?.TryGetPendingDocText(moduleName, display, out var pendingTagText)
                        == true
                        ? pendingTagText
                        : useLiveText ? shownText : ProjectReader.ReadSource(component);

                    if (string.IsNullOrEmpty(source))
                    {
                        continue;
                    }

                    var tags = CodeTags.Scan(source);

                    if (tags.Count > 0)
                    {
                        entry.Modules[moduleName] = tags;
                    }
                }

                scannedProjects[id] = entry;
            }

            catch (Exception ex)
            {
                hadSkippedProject = true;
                Log.Verbose($"tags: skipped a project during scan ({ex.GetType().Name}: {ex.Message})");
            }
        }

        _tagsWalked = true;

        lock (_tagsSeen)
        {
            if (!hadSkippedProject)
            {
                _tagsSeen.Clear();
            }

            foreach (var pair in scannedProjects)
            {
                _tagsSeen[pair.Key] = pair.Value;
            }
        }
    }

    /// <summary>Drops cached tags for workbooks that have closed and repaints if anything vanished.</summary>
    private void ForgetTags(IReadOnlyCollection<string> liveProjectIds)
    {
        var live = new HashSet<string>(liveProjectIds, StringComparer.OrdinalIgnoreCase);
        SurfaceCodeTag[]? toPublish = null;

        lock (_tagsSeen)
        {
            var removed = false;

            foreach (var id in _tagsSeen.Keys
                .Where(id => !live.Contains(id))
                .ToList())
            {
                _tagsSeen.Remove(id);
                removed = true;
            }

            if (removed)
            {
                var composed = ComposeTagsLocked();
                var fingerprint = TagsFingerprintOf(composed);

                if (!string.Equals(fingerprint, _lastTagsFingerprint, StringComparison.Ordinal))
                {
                    _lastTagsFingerprint = fingerprint;
                    toPublish = composed;
                }
            }
        }

        if (toPublish is not null)
        {
            _editorSurface?.ShowTags(new SetTagsMessage("setTags", toPublish));
        }
    }

    /// <summary>Drops cached tags for modules removed or renamed inside one project.</summary>
    private void PruneTags(string projectId, IEnumerable<string> live)
    {
        var keep = new HashSet<string>(live, StringComparer.OrdinalIgnoreCase);
        SurfaceCodeTag[]? toPublish = null;

        lock (_tagsSeen)
        {
            if (!_tagsSeen.TryGetValue(projectId, out var project))
            {
                return;
            }

            var removed = false;

            foreach (var stale in project.Modules.Keys
                .Where(name => !keep.Contains(name))
                .ToList())
            {
                project.Modules.Remove(stale);
                removed = true;
            }

            if (removed)
            {
                var composed = ComposeTagsLocked();
                var fingerprint = TagsFingerprintOf(composed);

                if (!string.Equals(fingerprint, _lastTagsFingerprint, StringComparison.Ordinal))
                {
                    _lastTagsFingerprint = fingerprint;
                    toPublish = composed;
                }
            }
        }

        if (toPublish is not null)
        {
            _editorSurface?.ShowTags(new SetTagsMessage("setTags", toPublish));
        }
    }

    /// <summary>
    /// Builds the flat sorted list of visible tags across all open non-ignored projects.
    /// Caller must hold <see cref="_tagsSeen"/>.
    /// </summary>
    private SurfaceCodeTag[] ComposeTagsLocked()
    {
        var rows = new List<SurfaceCodeTag>();
        var filterByKnownProjects = !_projectNames.IsEmpty;

        foreach (var (projectId, project) in _tagsSeen)
        {
            if (filterByKnownProjects && !_projectNames.ContainsKey(projectId))
            {
                continue;
            }

            var display = DisplayFromProjectId(projectId) ?? project.DisplayName;
            var vbaName = project.ProjectName ?? _projectVbaNames.GetValueOrDefault(projectId);

            if (IsProjectIgnored(projectId, display, vbaName))
            {
                continue;
            }

            foreach (var (moduleName, tags) in project.Modules)
            {
                foreach (var tag in tags)
                {
                    rows.Add(
                        new SurfaceCodeTag(
                            display,
                            moduleName,
                            tag.Line,
                            tag.Column,
                            tag.Tag,
                            tag.Category,
                            tag.Subcategory,
                            tag.Text
                        )
                    );
                }
            }
        }

        rows.Sort(static (left, right) =>
        {
            var byProject = StringComparer.OrdinalIgnoreCase.Compare(left.Project, right.Project);

            if (byProject != 0)
            {
                return byProject;
            }

            var byModule = StringComparer.OrdinalIgnoreCase.Compare(left.Module, right.Module);

            if (byModule != 0)
            {
                return byModule;
            }

            var byLine = left.Line.CompareTo(right.Line);
            return byLine != 0 ? byLine : left.Column.CompareTo(right.Column);
        });

        return [.. rows];
    }

    private static string TagsFingerprintOf(SurfaceCodeTag[] rows)
    {
        if (rows.Length == 0)
        {
            return string.Empty;
        }

        var builder = new StringBuilder(rows.Length * 48);

        foreach (var row in rows)
        {
            builder
                .Append(row.Project)
                .Append('\0')
                .Append(row.Module)
                .Append('\0')
                .Append(row.Line)
                .Append(':')
                .Append(row.Column)
                .Append('\0')
                .Append(row.Tag)
                .Append('|')
                .Append(row.Category)
                .Append('|')
                .Append(row.Subcategory)
                .Append('\0')
                .Append(row.Text)
                .Append('\n');
        }

        return builder.ToString();
    }

    private static bool SameTags(IReadOnlyList<CodeTag>? existing, IReadOnlyList<CodeTag> next)
    {
        if (existing is null)
        {
            return next.Count == 0;
        }

        if (existing.Count != next.Count)
        {
            return false;
        }

        for (var i = 0; i < existing.Count; i++)
        {
            if (existing[i] != next[i])
            {
                return false;
            }
        }

        return true;
    }
}
