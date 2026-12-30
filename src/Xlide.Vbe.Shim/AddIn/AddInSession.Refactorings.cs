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
    /// Writes an inline suppression above a finding's line, in any module of any open workbook.
    ///
    /// The directive's shape mirrors the analyzer's own suppression quick fix
    /// (diagnosticCodeActions.ts): the finding line's leading whitespace, then
    /// `' @xlide-analysis-disable-next-line <code>`. The lightbulb path applies the engine's
    /// edit; this one exists for the problems pane, whose findings live in modules that need not
    /// be open - so it goes through WriteModule, the hardened write, and inherits its refusals:
    /// a stopped project answers in words rather than raising the editor's reset dialog.
    /// </summary>
    private void OnSuppressFindingRequested(string module, string? projectDisplay, int line, string code)
    {
        var cachedRules = _analysisRuleCatalog?.Rules;

        if (cachedRules is null && _analysis is not null && _editorSurface is { } surface)
        {
            _ = Task.Run(async () =>
            {
                var catalog = await AnalysisRuleCatalogAsync().ConfigureAwait(false);
                surface.RunOnHostThread(() =>
                {
                    if (SuppressFinding(module, projectDisplay, line, code, catalog) is { } refused)
                    {
                        surface.Notify(refused);
                    }
                });
            });
            return;
        }

        if (SuppressFinding(module, projectDisplay, line, code, cachedRules) is { } refused)
        {
            _editorSurface?.Notify(refused);
        }
    }

    /// <summary>
    /// The mechanism behind it, shared with the analysis route so the api and the pane cannot
    /// drift. Null when the directive was written; the refusal in words otherwise.
    /// </summary>
    private string? SuppressFinding(
        string module,
        string? projectDisplay,
        int line,
        string code,
        EngineAnalysisRules? catalog = null
    )
    {
        try
        {
            // The developer's unwritten keystrokes reach the module first, so the directive is
            // inserted into the text as typed rather than as last written back.
            _editorSurface?.FlushEdits();

            var projectId = ProjectIdFromDisplay(projectDisplay);
            using var found = FindComponent(module, projectId, out var owner);

            if (found is null)
            {
                return $"Nothing named {module} to suppress in.";
            }

            var resolvedOwner = owner ?? projectId;
            var display = projectDisplay ?? DisplayFromProjectId(resolvedOwner);
            var nativeSource = ProjectReader.ReadSource(found);

            if (nativeSource is null)
            {
                return $"{module}'s text could not be read.";
            }

            var source = _editorSurface?.TryGetPendingDocText(module, display, out var pendingSource) == true
                ? pendingSource
                : nativeSource;

            var lines = source
                .Replace("\r\n", "\n", StringComparison.Ordinal)
                .Split('\n');

            if (line > lines.Length)
            {
                return $"{module} has no line {line} to suppress at.";
            }

            var ruleCode = code
                .Trim()
                .ToLowerInvariant();

            /*
             * THE DIRECTIVE IS CHOSEN BY THE RULE'S OWN SCOPE, read from the catalog.
             *
             * A module-scoped finding - option-explicit-missing is the owner's example - anchors
             * at (1,1), and a disable-next-line above it covers the line BELOW the directive,
             * which the re-anchored finding never sits on: the comment suppressed nothing, the
             * squiggle moved onto the directive itself, and the pane kept the row (the owner's
             * screenshot, 2026-08-27). Those rules take the FILE directive, at the very top,
             * which is the one place the analyzer accepts it. Everything line-anchored keeps the
             * next-line directive above the finding. The analyzer's own quick fix offers only
             * next-line today, module-scoped rules included - filed upstream.
             */
            var scopes = (catalog ?? _analysisRuleCatalog?.Rules)?.Rules.FirstOrDefault(
                one => string.Equals(one.Code, ruleCode, StringComparison.OrdinalIgnoreCase)
            )?.SuppressionScopes
                ?? [];
            var wholeModule = scopes.Contains("module", StringComparer.OrdinalIgnoreCase)
                && !scopes.Contains("line", StringComparer.OrdinalIgnoreCase);

            string rewritten;

            if (wholeModule)
            {
                var directive = $"' @xlide-analysis-disable-file {ruleCode}";
                rewritten = string.Join("\r\n", [directive, .. lines]);
            }

            else
            {
                var at = lines[line - 1];
                var indent = at[..(at.Length - at.TrimStart().Length)];
                var directive = $"{indent}' @xlide-analysis-disable-next-line {ruleCode}";
                rewritten = string.Join(
                    "\r\n",
                    [
                        .. lines[..(line - 1)],
                        directive,
                        .. lines[(line - 1)..]
                    ]
                );
            }

            if (
                ProjectModeOf(resolvedOwner) == BreakMode && _editorSurface?.ApplyDeferredHostEdit(
                    module,
                    display,
                    rewritten
                )
                == true
            )
            {
                _analysis?.Reanalyse();
                Log.Info(
                    $"analysis: staged break-deferred suppression {ruleCode} at {module}({line}) with an inline "
                        + $"{(wholeModule ? "disable-file" : "disable-next-line")} directive"
                );
                return null;
            }

            if (WriteModule(module, rewritten, resolvedOwner, hostRewrite: true, clearUnwritten: true) is { } refused)
            {
                return refused;
            }

            Log.Info(
                $"analysis: suppressed {ruleCode} at {module}({line}) with an inline "
                    + $"{(wholeModule ? "disable-file" : "disable-next-line")} directive"
            );
            return null;
        }

        catch (Exception ex)
        {
            Log.Error($"analysis: suppressing {code} at {module}({line}) failed", ex);
            return "The suppression could not be written; the log says why.";
        }
    }

    /// <summary>
    /// Answers the surface's request for the rule catalog and the standing overrides - the one
    /// payload the rules modal renders from.
    /// </summary>
    private void OnAnalysisRulesRequested(int requestId)
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        _ = Task.Run(
            async () =>
            {
                SurfaceAnalysisRule[] rules = [];
                var failed = true;

                try
                {
                    var catalog = await AnalysisRuleCatalogAsync().ConfigureAwait(false);
                    rules = catalog?.Rules
                        .Select(
                            rule => new SurfaceAnalysisRule(
                                rule.Code,
                                rule.Title,
                                rule.Category,
                                rule.DefaultSeverity,
                                rule.Allowed
                            )
                        )
                        .ToArray()
                        ?? [];
                    failed = catalog is null;
                }

                catch (Exception ex)
                {
                    Log.Error("analysis: the rules request failed", ex);
                }

                // THE REPLY CROSSES ON THE BROWSER'S OWN THREAD, like every reply in this file.
                // Posted from this pool thread it never arrives at all: PostWebMessageAsString
                // answers UI_E_WRONG_THREAD, the error lands in the log, and the page's ask times
                // out into "no catalog answer" - which is how the first build of this shipped a
                // lightbulb entry and a modal that could never load (2026-08-27, and the reason
                // AnswerFromEngine ends with RunOnHostThread).
                surface.RunOnHostThread(
                    () => surface.ShowAnalysisRules(
                        requestId,
                        rules,
                        _settings.AnalysisRuleSeverityOverrides ?? new(StringComparer.Ordinal),
                        failed
                    )
                );
            }
        );
    }

    /// <summary>
    /// Answers an outline request from the surface: a module's procedures for its tree node.
    /// The live text is captured when the request is about the module being edited; any other
    /// module answers from the engine's seeded copy, which is current as of the last write-back.
    /// </summary>
    private void OnOutlineRequested(int requestId, string moduleName, string? projectDisplay)
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        // The tree names the workbook its row belongs to, which is what makes a shared module
        // name unfold the right workbook's procedures.
        var projectId = ProjectIdFromDisplay(projectDisplay);
        // Pass the live surface text whenever the module is open on the editor surface so Outline
        // always reflects the exact latest keystrokes without racing the debounced didChange pipe.
        // If the module is not yet open on the surface (for example, clicking a module caret or an
        // ignored project that the analyzer skipped seeding), read its VBA source directly from the
        // host component so Explorer can always list its procedures (#562).
        var liveSource = surface.TextOf(moduleName, projectDisplay);
        string? liveModuleType = null;

        if (liveSource is null)
        {
            try
            {
                using var component = FindComponent(moduleName, projectId, out _);

                if (component is not null)
                {
                    liveSource = ProjectReader.ReadSource(component);
                    liveModuleType = ProjectReader.TypeName(component.GetInt32("Type"));
                }
            }

            catch
            {
                // Fall back to the engine's seeded copy if the component is temporarily unreadable.
            }
        }

        static SurfaceOutlineProcedure[] ScanFallback(string source) =>
        [
            .. Core.Vba.VbaOutlineScanner
                .Scan(source)
                .Select(
                    item => new SurfaceOutlineProcedure(item.Name, item.Kind, item.Line, item.EndLine, item.Visibility)
                )
        ];

        var analysis = _analysis;

        // When the analysis engine is still starting, restarting, or unavailable (for example,
        // cold startup or antivirus delay), answer immediately from the local VBA scanner instead
        // of returning failed:true and leaving Explorer's unfolded chevron empty (#562).
        if (analysis is null || !analysis.EngineIsUp)
        {
            if (liveSource is not null)
            {
                var scanned = ScanFallback(liveSource);
                Log.Info($"outline: {moduleName} -> {scanned.Length} procedure(s) (fallback)");
                surface.ShowOutline(requestId, scanned, failed: false, symbols: scanned, fallback: true);
            }

            else
            {
                surface.ShowOutline(requestId, [], failed: true);
            }

            return;
        }

        _ = Task.Run(
            async () =>
            {
                SurfaceOutlineProcedure[] procedures = [];
                SurfaceOutlineProcedure[]? symbols = null;
                var failed = false;
                var fallback = false;

                try
                {
                    using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                    var answered = await analysis
                        .OutlineFullAsync(moduleName, projectId, source: liveSource, deadline.Token, liveModuleType)
                        .ConfigureAwait(false);

                    if (answered is not null)
                    {
                        static SurfaceOutlineProcedure MapOutline(EngineOutlineProcedure item) =>
                            new(
                                item.Name,
                                item.Kind,
                                item.Line,
                                item.EndLine,
                                item.Visibility,
                                item.Detail,
                                item.Children is { Length: > 0 } kids ? [.. kids.Select(MapOutline)] : null
                            );

                        procedures = [.. answered.Procedures.Select(MapOutline)];
                        symbols = answered.Symbols is not null ? [.. answered.Symbols.Select(MapOutline)] : procedures;

                        // Guard against transient unseeded or parser-bailout empties when live source
                        // visibly declares top-level members (#562).
                        if (procedures.Length == 0 && liveSource is { Length: > 0 })
                        {
                            var scanned = ScanFallback(liveSource);

                            if (scanned.Length > 0)
                            {
                                procedures = scanned;
                                symbols = symbols is { Length: > 0 } ? symbols : scanned;
                                fallback = true;
                            }
                        }
                    }

                    else if (liveSource is not null)
                    {
                        procedures = ScanFallback(liveSource);
                        symbols = procedures;
                        fallback = true;
                    }

                    else
                    {
                        failed = true;
                    }

                    Log.Info(
                        $"outline: {moduleName} -> {procedures.Length} procedure(s){(fallback ? " (fallback)" : "")}"
                    );
                }

                catch (Exception ex)
                {
                    if (liveSource is not null)
                    {
                        procedures = ScanFallback(liveSource);
                        symbols = procedures;
                        fallback = true;
                        Log.Info(
                            $"outline: {moduleName} -> {procedures.Length} procedure(s) (fallback after {ex.GetType().Name})"
                        );
                    }

                    else
                    {
                        failed = true;
                        Log.Info($"outline: {moduleName} failed ({ex.GetType().Name})");
                    }
                }

                surface.RunOnHostThread(() => surface.ShowOutline(requestId, procedures, failed, symbols, fallback));
            }
        );
    }

    /// <summary>
    /// Renames a symbol everywhere it is used in the workbook, whether its module has a tab open
    /// or not (the developer, 2026-08-06).
    ///
    /// The write goes through the same writer every other module write uses, which reaches a
    /// module through the object model and so does not care whether anything is showing it. Open
    /// tabs are then given the new text, because the page's model is what the developer is
    /// looking at and it would otherwise still say the old name.
    ///
    /// All or nothing. The engine refuses rather than returning a partial answer, and a write
    /// that fails part-way is reported as what it is: a rename that stopped, naming the modules
    /// that did change. A rename that quietly reaches most of a project compiles until the module
    /// nobody renamed runs.
    /// </summary>
    private readonly record struct RefactoringApplyPlan(
        string? Refused,
        (string Module, string Source)[] Edits,
        string UndoOld,
        string UndoNew,
        Action<EditorSurface, string?>? CustomHostStep = null
    );

    /// <summary>
    /// Shared AOT-safe host driver for every engine-backed refactoring: flushes unwritten typing,
    /// queries the analyzer off the STA thread under a 20s deadline, captures pre-edit module
    /// texts for undo, writes all modified modules on the host thread, and runs a single tab-strip
    /// publish and full analysis pass for the whole batch.
    /// </summary>
    private void ApplyRefactoringFromEngine<TOutcome>(
        string logTag,
        Func<string, string> formatFailureContext,
        string notOpenMessage,
        string unavailableMessage,
        string exceptionMessage,
        string stopPhrase,
        bool refuseWhenNoneWritten,
        Func<AnalysisService, string, CancellationToken, Task<(
            TOutcome? Answer,
            string? ProjectId,
            bool Available
        )>> queryEngine,
        Func<TOutcome, string, RefactoringApplyPlan> buildPlan,
        Action<string> replyRefused,
        Action<EditorSurface, TOutcome, string, IReadOnlyList<string>, string?> replyApplied
    )
    {
        var surface = _editorSurface;
        var module = surface?.Module;

        if (surface is null || module is null || _analysis is not { } analysis)
        {
            replyRefused(notOpenMessage);
            return;
        }

        surface.FlushEdits();
        var targetProjectId = _shownProject;

        _ = Task.Run(
            async () =>
            {
                TOutcome? answer = default;
                var available = false;
                var resolvedProjectId = targetProjectId;
                string? refused = null;

                try
                {
                    using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(20));
                    var (engineAnswer, engineProjectId, engineAvailable) = await queryEngine(
                        analysis,
                        module,
                        deadline.Token
                    ).ConfigureAwait(false);
                    available = engineAvailable;

                    if (!available || engineAnswer is null)
                    {
                        refused = unavailableMessage;
                    }

                    else
                    {
                        answer = engineAnswer;
                        resolvedProjectId = engineProjectId ?? targetProjectId;
                    }
                }

                catch (Exception ex)
                {
                    refused = exceptionMessage;
                    Log.Info($"{logTag}: {formatFailureContext(module)} failed ({ex.GetType().Name})");
                }

                if (refused is not null)
                {
                    var why = refused;
                    surface.RunOnHostThread(() => replyRefused(why));
                    return;
                }

                var made = answer!;
                var plan = buildPlan(made, module);

                if (plan.Refused is { } planRefused)
                {
                    surface.RunOnHostThread(() => replyRefused(planRefused));
                    return;
                }

                var applyProjectId = resolvedProjectId;

                if (plan.CustomHostStep is { } customStep)
                {
                    surface.RunOnHostThread(() => customStep(surface, applyProjectId));
                    return;
                }

                surface.RunOnHostThread(
                    () =>
                    {
                        surface.FlushEdits();
                        var inBreak = ProjectModeOf(applyProjectId) == BreakMode;
                        var applyDisplay = DisplayFromProjectId(applyProjectId);

                        if (inBreak && plan.Edits.Length > 0)
                        {
                            // Single-module refactoring/Quick Fix/local Rename while paused: when the module is open
                            // on the surface, always stage directly into its deferred Break Mode buffer so writeback
                            // stays deferred until Continue/Step/Save/Compile or Reset (#607).
                            if (plan.Edits.Length == 1)
                            {
                                var (onlyModule, onlySource) = plan.Edits[0];

                                if (surface.ApplyDeferredHostEdit(onlyModule, applyDisplay, onlySource))
                                {
                                    FinishDeferredBatchRefresh();
                                    replyApplied(surface, made, module, [onlyModule], null);
                                    return;
                                }
                            }

                            // Multi-module refactoring/Rename while paused: validate ALL affected modules
                            // before touching module 0 so a signature/structural edit never half-applies.
                            foreach (var (checkModule, checkSource) in plan.Edits)
                            {
                                using var checkComp = FindComponent(checkModule, applyProjectId, out _);
                                var checkBaseline = checkComp is null ? null : ProjectReader.ReadSource(checkComp);

                                if (
                                    checkBaseline is null
                                        || Core.Editor.BreakModeEditPlan.Plan(checkBaseline, checkSource).Kind
                                            == Core.Editor.BreakModeEditKind.RequiresReset
                                )
                                {
                                    var why = $"{checkModule} was not written while stopped: this edit may reset the debugger. "
                                        + "Keep debugging with the edit held in XLIDE, or Reset and apply it.";
                                    var allStopped = $"'{checkModule}' could not be written, so {stopPhrase}. {why}";

                                    if (refuseWhenNoneWritten)
                                    {
                                        replyRefused(allStopped);
                                    }

                                    else
                                    {
                                        replyApplied(surface, made, module, [], allStopped);
                                    }

                                    return;
                                }
                            }
                        }

                        var before = CaptureBefore(plan.Edits.Select(one => one.Module), applyProjectId);
                        var effectiveBefore = plan.Edits.ToDictionary(
                            one => one.Module,
                            one => surface.TryGetPendingDocText(one.Module, applyDisplay, out var pend)
                                ? pend
                                : before.FirstOrDefault(
                                    b => string.Equals(b.Module, one.Module, StringComparison.OrdinalIgnoreCase)
                                ).Text,
                            StringComparer.OrdinalIgnoreCase
                        );
                        var written = new List<string>(plan.Edits.Length);
                        string? stopped = null;

                        foreach (var (editModule, editSource) in plan.Edits)
                        {
                            try
                            {
                                if (
                                    WriteModule(
                                        editModule,
                                        editSource,
                                        applyProjectId,
                                        hostRewrite: true,
                                        clearUnwritten: true,
                                        deferBatchRefresh: true
                                    ) is { } why
                                )
                                {
                                    stopped = $"'{editModule}' could not be written, so {stopPhrase}. {why}";
                                    break;
                                }

                                written.Add(editModule);
                            }

                            catch (Exception ex)
                            {
                                stopped = $"'{editModule}' could not be written, so {stopPhrase}.";
                                Log.Error($"{logTag}: writing {editModule} failed", ex);
                                break;
                            }
                        }

                        if (inBreak && stopped is not null && written.Count > 0)
                        {
                            // Roll back earlier modules atomically if VBE7 refused a later module in Break Mode
                            // (for example on an active caller call-site line).
                            using var decliner = DialogWatch.DecliningConfirmations();

                            for (var r = written.Count - 1; r >= 0; r--)
                            {
                                var prevMod = written[r];
                                var prevNative = before.FirstOrDefault(
                                    b => string.Equals(b.Module, prevMod, StringComparison.OrdinalIgnoreCase)
                                ).Text;
                                var appliedEdit = plan.Edits.FirstOrDefault(
                                    e => string.Equals(e.Module, prevMod, StringComparison.OrdinalIgnoreCase)
                                ).Source;

                                if (prevNative is not null && appliedEdit is not null)
                                {
                                    var fwdPlan = Core.Editor.BreakModeEditPlan.Plan(prevNative, appliedEdit);

                                    try
                                    {
                                        using var comp = FindComponent(prevMod, applyProjectId, out _);
                                        using var codeMod = comp?.GetObject("CodeModule");

                                        if (codeMod is not null && fwdPlan.Changes.Count > 0)
                                        {
                                            RollbackBreakModeLines(
                                                codeMod,
                                                fwdPlan.Changes,
                                                failedIndex: -1,
                                                deletedCurrent: false
                                            );
                                            var prevKey = WrittenKey(prevMod, applyDisplay);
                                            _writtenModules[prevKey] = prevNative;
                                            _breakNativeBaselines[prevKey] = prevNative;
                                            _editorSurface?.NoteNativeBaseline(prevMod, applyDisplay, prevNative);
                                        }
                                    }

                                    catch (Exception rbEx)
                                    {
                                        Log.Error($"{logTag}: could not roll back {prevMod}", rbEx);
                                    }

                                    var prevEff = effectiveBefore.GetValueOrDefault(prevMod) ?? prevNative;

                                    if (!string.Equals(prevEff, prevNative, StringComparison.Ordinal))
                                    {
                                        surface.ApplyDeferredHostEdit(prevMod, applyDisplay, prevEff);
                                    }

                                    else
                                    {
                                        surface.Sync(prevMod, applyDisplay, prevNative, clearUnwritten: true);
                                    }
                                }
                            }

                            written.Clear();
                        }

                        if (written.Count > 0)
                        {
                            _undoableRename = new RenameUndo(plan.UndoOld, plan.UndoNew, null, applyProjectId, before);
                            FinishDeferredBatchRefresh();
                        }

                        else if (refuseWhenNoneWritten && stopped is not null)
                        {
                            replyRefused(stopped);
                            return;
                        }

                        replyApplied(surface, made, module, written, stopped);
                    }
                );
            }
        );
    }

    private void OnRenameRequested(int requestId, int offset, string newName)
    {
        string? oldName = null;
        ApplyRefactoringFromEngine(
            logTag: "rename",
            formatFailureContext: m => $"{m}@{offset}",
            notOpenMessage: "There is nothing here to rename.",
            unavailableMessage: "The analyzer is not available, so nothing was renamed.",
            exceptionMessage: "The rename could not be worked out, so nothing was renamed.",
            stopPhrase: "the rename stopped there",
            refuseWhenNoneWritten: false,
            queryEngine: async (analysis, module, token) =>
            {
                var answered = await analysis
                    .RenameAsync(module, offset, newName, token)
                    .ConfigureAwait(false);
                return answered is { } o ? (o.Answer, o.ProjectId, true) : (null, null, false);
            },
            buildPlan: (made, _) =>
            {
                oldName = made.OldName;

                if (made.Refused is not null)
                {
                    return new RefactoringApplyPlan(made.Refused, [], string.Empty, string.Empty);
                }

                if (made.Module is { } component)
                {
                    return new RefactoringApplyPlan(
                        null,
                        [],
                        string.Empty,
                        string.Empty,
                        (surface, projectId) => ApplyModuleRename(
                            requestId,
                            component,
                            projectId,
                            newName,
                            made.Modules
                        )
                    );
                }

                if (made.Modules.Length == 0)
                {
                    return new RefactoringApplyPlan("Nothing to rename.", [], string.Empty, string.Empty);
                }

                return new RefactoringApplyPlan(
                    null,
                    [.. made.Modules.Select(entry => (entry.Module, entry.Source))],
                    oldName ?? string.Empty,
                    newName
                );
            },
            replyRefused: why => _editorSurface?.ShowRenamed(requestId, oldName, newName, [], 0, why),
            replyApplied: (surface, made, _, written, stopped) =>
            {
                var replaced = made.Modules.Sum(entry => entry.Replaced);
                Log.Info($"rename: {oldName} -> {newName}, {replaced} use(s) in {written.Count} module(s)");
                surface.ShowRenamed(requestId, oldName, newName, [.. written], replaced, stopped);
            }
        );
    }

    /// <summary>
    /// Turns a local into a parameter, and gives every call site the value it used to be assigned.
    /// </summary>
    private void OnIntroduceParameterRequested(int requestId, int offset) =>
        ApplyRefactoringFromEngine(
            logTag: "parameter",
            formatFailureContext: m => $"{m}@{offset}",
            notOpenMessage: "There is nothing open to work on.",
            unavailableMessage: "The analyzer is not available, so nothing changed.",
            exceptionMessage: "The parameter could not be worked out, so nothing changed.",
            stopPhrase: "it stopped there",
            refuseWhenNoneWritten: false,
            queryEngine: async (analysis, module, token) =>
            {
                var answered = await analysis
                    .IntroduceParameterAsync(module, offset, token)
                    .ConfigureAwait(false);
                return answered is { } o ? (o.Answer, o.ProjectId, true) : (null, null, false);
            },
            buildPlan: (made, module) =>
            {
                if (made.Refused is not null)
                {
                    return new RefactoringApplyPlan(made.Refused, [], string.Empty, string.Empty);
                }

                if (made.Modules is null || made.Modules.Length == 0)
                {
                    return new RefactoringApplyPlan(
                        "The engine did not say what the modules should hold, so nothing changed.",
                        [],
                        string.Empty,
                        string.Empty
                    );
                }

                return new RefactoringApplyPlan(
                    null,
                    [.. made.Modules.Select(entry => (entry.Module, entry.Source))],
                    made.Parameter ?? string.Empty,
                    made.Procedure ?? module
                );
            },
            replyRefused: why => _editorSurface?.ShowParameterIntroduced(requestId, null, null, null, null, [], 0, why),
            replyApplied: (surface, made, _, written, stopped) =>
            {
                Log.Info(
                    $"parameter: {made.Parameter} As {made.Type} on {made.Procedure}, {made.CallSites ?? 0} call site(s)"
                );
                surface.ShowParameterIntroduced(
                    requestId,
                    made.Parameter,
                    made.Type,
                    made.Value,
                    made.Procedure,
                    [.. written],
                    made.CallSites ?? 0,
                    stopped
                );
            }
        );

    /// <summary>
    /// Moves a procedure into another module, repointing every qualified call site that named the old one.
    /// </summary>
    private void OnMoveToModuleRequested(int requestId, int offset, string targetModule) =>
        ApplyRefactoringFromEngine(
            logTag: "move",
            formatFailureContext: m => $"{m}@{offset} to {targetModule}",
            notOpenMessage: "There is nothing open to move from.",
            unavailableMessage: "The analyzer is not available, so nothing was moved.",
            exceptionMessage: "The move could not be worked out, so nothing changed.",
            stopPhrase: "the move stopped there",
            refuseWhenNoneWritten: false,
            queryEngine: async (analysis, module, token) =>
            {
                var answered = await analysis
                    .MoveToModuleAsync(module, offset, targetModule, token)
                    .ConfigureAwait(false);
                return answered is { } o ? (o.Answer, o.ProjectId, true) : (null, null, false);
            },
            buildPlan: (made, module) =>
            {
                if (made.Refused is not null)
                {
                    return new RefactoringApplyPlan(made.Refused, [], string.Empty, string.Empty);
                }

                if (made.Modules is null || made.Modules.Length == 0)
                {
                    return new RefactoringApplyPlan(
                        "The engine did not say what the modules should hold, so nothing changed.",
                        [],
                        string.Empty,
                        string.Empty
                    );
                }

                return new RefactoringApplyPlan(
                    null,
                    [.. made.Modules.Select(entry => (entry.Module, entry.Source))],
                    made.From ?? module,
                    made.To ?? targetModule
                );
            },
            replyRefused: why => _editorSurface?.ShowMoved(requestId, null, null, null, [], 0, why),
            replyApplied: (surface, made, _, written, stopped) =>
            {
                Log.Info(
                    $"move: {made.Moved} from {made.From} to {made.To}, "
                        + $"{written.Count} module(s), {made.Requalified ?? 0} call site(s) repointed"
                );
                surface.ShowMoved(
                    requestId,
                    made.Moved,
                    made.From,
                    made.To,
                    [.. written],
                    made.Requalified ?? 0,
                    stopped
                );
            }
        );

    /// <summary>
    /// Replaces a local variable with its assigned expression and removes its declaration.
    /// </summary>
    private void OnInlineVariableRequested(int requestId, int offset) =>
        ApplyRefactoringFromEngine(
            logTag: "inline",
            formatFailureContext: m => $"{m}@{offset}",
            notOpenMessage: "There is nothing open to inline in.",
            unavailableMessage: "The analyzer is not available, so nothing was inlined.",
            exceptionMessage: "The value could not be worked out, so nothing changed.",
            stopPhrase: "nothing was inlined",
            refuseWhenNoneWritten: true,
            queryEngine: async (analysis, module, token) =>
            {
                var answered = await analysis
                    .InlineVariableAsync(module, offset, token)
                    .ConfigureAwait(false);
                return answered is { } o ? (o.Answer, o.ProjectId, true) : (null, null, false);
            },
            buildPlan: (made, module) =>
            {
                if (made.Refused is not null)
                {
                    return new RefactoringApplyPlan(made.Refused, [], string.Empty, string.Empty);
                }

                if (made.Source is null)
                {
                    return new RefactoringApplyPlan(
                        "The engine did not say what the module should hold, so nothing changed.",
                        [],
                        string.Empty,
                        string.Empty
                    );
                }

                return new RefactoringApplyPlan(
                    null,
                    [(module, made.Source)],
                    made.Variable ?? string.Empty,
                    made.Value ?? string.Empty
                );
            },
            replyRefused: why => _editorSurface?.ShowVariableInlined(requestId, null, null, 0, null, why),
            replyApplied: (surface, made, module, _, _) =>
            {
                Log.Info($"inline: {made.Variable} -> {made.Value} in {module}, {made.Replaced} use(s)");
                surface.ShowVariableInlined(requestId, made.Variable, made.Value, made.Replaced ?? 0, module, null);
            }
        );

    /// <summary>
    /// Gives a selected expression a name: a declaration and its assignment above the statement it
    /// came from, and the selection replaced by the name.
    /// </summary>
    private void OnExtractVariableRequested(int requestId, int startOffset, int endOffset, string newName) =>
        ApplyRefactoringFromEngine(
            logTag: "variable",
            formatFailureContext: m => $"{m} {startOffset}-{endOffset}",
            notOpenMessage: "There is nothing open to extract from.",
            unavailableMessage: "The analyzer is not available, so nothing was extracted.",
            exceptionMessage: "The expression could not be worked out, so nothing changed.",
            stopPhrase: "nothing was extracted",
            refuseWhenNoneWritten: true,
            queryEngine: async (analysis, module, token) =>
            {
                var answered = await analysis
                    .ExtractVariableAsync(module, startOffset, endOffset, newName, token)
                    .ConfigureAwait(false);
                return answered is { } o ? (o.Answer, o.ProjectId, true) : (null, null, false);
            },
            buildPlan: (made, module) =>
            {
                if (made.Refused is not null)
                {
                    return new RefactoringApplyPlan(made.Refused, [], string.Empty, string.Empty);
                }

                if (made.Source is null)
                {
                    return new RefactoringApplyPlan(
                        "The engine did not say what the module should hold, so nothing changed.",
                        [],
                        string.Empty,
                        string.Empty
                    );
                }

                return new RefactoringApplyPlan(
                    null,
                    [(module, made.Source)],
                    made.Expression ?? newName,
                    made.Variable ?? newName
                );
            },
            replyRefused: why => _editorSurface?.ShowVariableExtracted(requestId, null, null, false, null, null, why),
            replyApplied: (surface, made, module, _, _) =>
            {
                Log.Info($"variable: {made.Variable} As {made.Type} = {made.Expression} in {module}");
                surface.ShowVariableExtracted(
                    requestId,
                    made.Variable,
                    made.Type,
                    made.IsObject ?? false,
                    made.Expression,
                    module,
                    null
                );
            }
        );

    /// <summary>
    /// Puts a property pair in front of a module variable and makes the variable private.
    /// </summary>
    private void OnEncapsulateFieldRequested(int requestId, string fieldName) =>
        ApplyRefactoringFromEngine(
            logTag: "encapsulate",
            formatFailureContext: m => $"{m}.{fieldName}",
            notOpenMessage: "There is nothing open to encapsulate in.",
            unavailableMessage: "The analyzer is not available, so nothing was changed.",
            exceptionMessage: "The property could not be worked out, so nothing changed.",
            stopPhrase: "nothing was encapsulated",
            refuseWhenNoneWritten: true,
            queryEngine: async (analysis, module, token) =>
            {
                var answered = await analysis
                    .EncapsulateFieldAsync(module, fieldName, token)
                    .ConfigureAwait(false);
                return answered is { } o ? (o.Answer, o.ProjectId, true) : (null, null, false);
            },
            buildPlan: (made, module) =>
            {
                if (made.Refused is not null)
                {
                    return new RefactoringApplyPlan(made.Refused, [], string.Empty, string.Empty);
                }

                if (made.Source is null)
                {
                    return new RefactoringApplyPlan(
                        "The engine did not say what the module should hold, so nothing changed.",
                        [],
                        string.Empty,
                        string.Empty
                    );
                }

                return new RefactoringApplyPlan(
                    null,
                    [(module, made.Source)],
                    made.Field ?? fieldName,
                    made.BackingField ?? fieldName
                );
            },
            replyRefused: why => _editorSurface?.ShowEncapsulated(requestId, null, null, [], null, why),
            replyApplied: (surface, made, module, _, _) =>
            {
                Log.Info($"encapsulate: {module}.{made.Field} is now a property over {made.BackingField}");
                surface.ShowEncapsulated(requestId, made.Field, made.BackingField, made.Accessors ?? [], module, null);
            }
        );

    /// <summary>
    /// Writes the stubs a class owes the interfaces it declares.
    /// </summary>
    private void OnImplementInterfaceRequested(int requestId, string? interfaceName) =>
        ApplyRefactoringFromEngine(
            logTag: "implement",
            formatFailureContext: static m => m,
            notOpenMessage: "There is nothing open to implement into.",
            unavailableMessage: "The analyzer is not available, so nothing was written.",
            exceptionMessage: "The members could not be worked out, so nothing changed.",
            stopPhrase: "nothing was implemented",
            refuseWhenNoneWritten: true,
            queryEngine: async (analysis, module, token) =>
            {
                var answered = await analysis
                    .ImplementInterfaceAsync(module, interfaceName, token)
                    .ConfigureAwait(false);
                return answered is { } o ? (o.Answer, o.ProjectId, true) : (null, null, false);
            },
            buildPlan: (made, module) =>
            {
                if (made.Refused is not null)
                {
                    return new RefactoringApplyPlan(made.Refused, [], string.Empty, string.Empty);
                }

                if (made.Source is null)
                {
                    return new RefactoringApplyPlan(
                        "The engine did not say what the module should hold, so nothing changed.",
                        [],
                        string.Empty,
                        string.Empty
                    );
                }

                var interfaces = made.Interfaces ?? [];
                return new RefactoringApplyPlan(
                    null,
                    [(module, made.Source)],
                    module,
                    interfaces.Length > 0 ? interfaces[0] : module
                );
            },
            replyRefused: why => _editorSurface?.ShowImplemented(requestId, [], [], null, why),
            replyApplied: (surface, made, module, _, _) =>
            {
                var interfaces = made.Interfaces ?? [];
                var added = made.Added ?? [];
                Log.Info($"implement: {module} gained {added.Length} member(s) of {string.Join(", ", interfaces)}");
                surface.ShowImplemented(requestId, interfaces, added, module, null);
            }
        );

    /// <summary>
    /// Lifts the selected lines into a Private procedure below the one they came from.
    /// </summary>
    private void OnExtractMethodRequested(int requestId, int startLine, int endLine, string newName) =>
        ApplyRefactoringFromEngine(
            logTag: "extract",
            formatFailureContext: m => $"{m} {startLine}-{endLine}",
            notOpenMessage: "There is nothing open to extract from.",
            unavailableMessage: "The analyzer is not available, so nothing was extracted.",
            exceptionMessage: "The extraction could not be worked out, so nothing changed.",
            stopPhrase: "nothing was extracted",
            refuseWhenNoneWritten: true,
            queryEngine: async (analysis, module, token) =>
            {
                var answered = await analysis
                    .ExtractMethodAsync(module, startLine, endLine, newName, token)
                    .ConfigureAwait(false);
                return answered is { } o ? (o.Answer, o.ProjectId, true) : (null, null, false);
            },
            buildPlan: (made, module) =>
            {
                if (made.Refused is not null)
                {
                    return new RefactoringApplyPlan(made.Refused, [], string.Empty, string.Empty);
                }

                if (made.Source is null)
                {
                    return new RefactoringApplyPlan(
                        "The engine did not say what the module should hold, so nothing changed.",
                        [],
                        string.Empty,
                        string.Empty
                    );
                }

                return new RefactoringApplyPlan(
                    null,
                    [(module, made.Source)],
                    made.From ?? module,
                    made.Procedure ?? newName
                );
            },
            replyRefused: why => _editorSurface?.ShowExtracted(requestId, null, null, null, null, why),
            replyApplied: (surface, made, module, _, _) =>
            {
                Log.Info($"extract: {made.From} -> {made.Procedure} in {module} ({made.Signature})");
                surface.ShowExtracted(requestId, made.Procedure, made.From, made.Signature, module, null);
            }
        );

    /// <summary>
    /// Renames a module and everything that names it, across the workbook, whether each module
    /// has a tab open or not.
    ///
    /// THE ORDER IS THE WHOLE PROBLEM. Rename the component first and every qualified call points
    /// at a module that no longer exists; rewrite the calls first and they point at one that does
    /// not exist yet. Either way the project does not compile in between, and a failure part-way
    /// leaves it there.
    ///
    /// So nothing is written until everything is known. The engine works out every module's new
    /// text and hands it back whole, having already refused a name that is taken, is not an
    /// identifier, or is a keyword. Only then is the component renamed - the one step that can
    /// still be refused by the host - and only if THAT succeeds is a single line of code written.
    /// The window where the project is inconsistent is the gap between two operations that have
    /// both already been proven possible.
    /// </summary>
    private void OnModuleRenameRequested(int requestId, string moduleName, string? projectDisplay, string newName)
    {
        var surface = _editorSurface;

        if (surface is null || _analysis is not { } analysis)
        {
            _editorSurface?.ShowRenamed(requestId, moduleName, newName, [], 0, "There is nothing here to rename.");
            return;
        }

        surface.FlushEdits();
        var projectId = ProjectIdFromDisplay(projectDisplay);
        var targetProjectId = projectId ?? _shownProject;

        _ = Task.Run(async () =>
        {
            Xlide.Vbe.Core.Engine.EngineRenamedModule[] modules = [];
            string? refused = null;
            var resolvedProjectId = targetProjectId;

            try
            {
                using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(20));
                var answered = await analysis
                    .RenameModuleAsync(moduleName, projectId, newName, deadline.Token)
                    .ConfigureAwait(false);

                if (answered is not { } outcome)
                {
                    refused = "The analyzer is not available, so nothing was renamed.";
                }

                else
                {
                    refused = outcome.Answer.Refused;
                    modules = outcome.Answer.Modules;
                    resolvedProjectId = outcome.ProjectId ?? targetProjectId;
                }
            }

            catch (Exception ex)
            {
                refused = "The rename could not be worked out, so nothing was renamed.";
                Log.Info($"renameModule: {moduleName} failed ({ex.GetType().Name})");
            }

            if (refused is not null)
            {
                surface.RunOnHostThread(() => surface.ShowRenamed(requestId, moduleName, newName, [], 0, refused));
                return;
            }

            surface.RunOnHostThread(() => ApplyModuleRename(requestId, moduleName, resolvedProjectId, newName, modules));
        });
    }

    /// <summary>
    /// What one rename changed, kept so it can be put back.
    ///
    /// A rename is the one operation here that edits several modules at once, and the editor's
    /// undo stack is PER MODEL: Ctrl+Z in the module you are looking at reverses that module's
    /// share and leaves every other one renamed, which is a half-renamed project and worse than
    /// no undo at all. So the reversal is the add-in's, over the same modules the rename touched.
    ///
    /// One slot. A second rename replaces it - undo goes back one step, the way the operation is
    /// one step - and the texts are the ones read out of the modules immediately before writing,
    /// not the ones the engine was given, because the editor rewrites what it is handed.
    /// </summary>
    private sealed record RenameUndo(
        string OldName,
        string NewName,
        string? Component,
        string? ProjectId,
        (string Module, string Text)[] Before
    );

    private RenameUndo? _undoableRename;

    /// <summary>Reads what each module holds now, so a rename can be put back exactly.</summary>
    private (string Module, string Text)[] CaptureBefore(IEnumerable<string> modules, string? projectId)
    {
        var captured = new List<(string, string)>();

        foreach (var module in modules)
        {
            try
            {
                using var component = FindComponent(module, projectId, out _);
                var text = component is null ? null : ProjectReader.ReadSource(component);

                if (text is null)
                {
                    continue;
                }

                captured.Add((module, text));
            }

            catch (Exception ex)
            {
                Log.Verbose($"rename: {module} could not be captured for undo ({ex.GetType().Name})");
            }
        }

        return [.. captured];
    }

    /// <summary>
    /// What an undo came to, for a caller that is not the page. The page learns all of this from
    /// ShowRenamed; a script calling the same operation through the door used to be told `ran:
    /// true` whether the undo restored six modules, restored two and stopped, or found nothing to
    /// undo at all - and the message explaining which went to a page request id the door invented.
    /// </summary>
    internal readonly record struct UndoRenameOutcome(
        bool Undone,
        string? From,
        string? To,
        string[] Modules,
        string? Stopped
    );

    /// <summary>
    /// Puts the last rename back: every module's text as it was, and the component's old name.
    /// The component goes last, mirroring the order the rename does it in.
    /// </summary>
    private UndoRenameOutcome UndoRename(int requestId)
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return new UndoRenameOutcome(false, null, null, [], "the surface is not up");
        }

        if (_undoableRename is not { } undo)
        {
            surface.ShowRenamed(requestId, null, null, [], 0, "There is no rename to undo.");
            return new UndoRenameOutcome(false, null, null, [], "There is no rename to undo.");
        }

        surface.FlushEdits();
        var restored = new List<string>(undo.Before.Length);
        string? stopped = null;

        foreach (var (module, text) in undo.Before)
        {
            // The module answers to its NEW name now, if it was the one renamed.
            var target = undo.Component is { } renamed
                && string.Equals(module, renamed, StringComparison.OrdinalIgnoreCase)
                ? undo.NewName
                : module;

            try
            {
                if (
                    WriteModule(
                        target,
                        text,
                        undo.ProjectId,
                        hostRewrite: true,
                        clearUnwritten: true,
                        deferBatchRefresh: true
                    ) is { } refused
                )
                {
                    stopped = $"'{target}' could not be written, so the undo stopped there. {refused}";
                    break;
                }

                restored.Add(module);
            }

            catch (Exception ex)
            {
                stopped = $"'{target}' could not be written, so the undo stopped there.";
                Log.Error($"undo rename: writing {target} failed", ex);
                break;
            }
        }

        if (stopped is null && undo.Component is { } component)
        {
            try
            {
                using var found = FindComponent(undo.NewName, undo.ProjectId, out _);

                if (found is null)
                {
                    stopped = $"'{undo.NewName}' could not be found, so it could not be renamed back to '{component}'.";
                }

                else
                {
                    found.SetString("Name", component);
                    AdoptRename(undo.NewName, component, undo.ProjectId);
                }
            }

            catch (Exception ex)
            {
                stopped = $"The editor would not rename '{undo.NewName}' back to '{component}'.";
                Log.Error($"undo rename: the component would not go back", ex);
            }
        }

        Log.Info($"undo rename: {undo.NewName} -> {undo.OldName}, {restored.Count} module(s)");

        // Spent either way. An undo that half-worked must not be offered again, because the
        // texts it holds no longer describe what is there.
        _undoableRename = null;

        ComponentsChanged();
        surface.ShowRenamed(requestId, undo.NewName, undo.OldName, [.. restored], restored.Count, stopped);

        return new UndoRenameOutcome(stopped is null, undo.NewName, undo.OldName, [.. restored], stopped);
    }

    /// <summary>
    /// Renames the component first (the step the host can refuse with nothing changed), then
    /// writes every referencing module's updated text and refreshes once after the batch.
    /// </summary>
    private void ApplyModuleRename(
        int requestId,
        string moduleName,
        string? projectId,
        string newName,
        Xlide.Vbe.Core.Engine.EngineRenamedModule[] modules
    )
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        surface.FlushEdits();

        if (ProjectModeOf(projectId ?? _shownProject) != DesignMode)
        {
            surface.ShowRenamed(
                requestId,
                moduleName,
                newName,
                [],
                0,
                $"The editor would not rename '{moduleName}', so nothing was renamed."
            );
            return;
        }

        // Captured BEFORE the component is renamed, while every module still answers to the name
        // it has now - including the one about to change.
        var before = CaptureBefore(modules.Select(entry => entry.Module), projectId);

        string actual;

        try
        {
            using var found = FindComponent(moduleName, projectId, out _);

            if (found is null)
            {
                surface.ShowRenamed(
                    requestId,
                    moduleName,
                    newName,
                    [],
                    0,
                    $"'{moduleName}' could not be found, so nothing was renamed."
                );
                return;
            }

            found.SetString("Name", newName);
            actual = found.GetString("Name") ?? newName;
        }

        catch (Exception ex)
        {
            Log.Error($"renameModule: the host refused to rename {moduleName}", ex);
            surface.ShowRenamed(
                requestId,
                moduleName,
                newName,
                [],
                0,
                $"The editor would not rename '{moduleName}', so nothing was renamed."
            );
            return;
        }

        AdoptRename(moduleName, actual, projectId);

        _undoableRename = new RenameUndo(moduleName, actual, moduleName, projectId, before);

        var written = new List<string>(modules.Length);
        var replaced = 0;
        string? stopped = null;

        foreach (var entry in modules)
        {
            // A module that mentions the renamed one may BE the renamed one; it answers to its
            // new name now.
            var target = string.Equals(entry.Module, moduleName, StringComparison.OrdinalIgnoreCase)
                ? actual
                : entry.Module;

            try
            {
                if (
                    WriteModule(
                        target,
                        entry.Source,
                        projectId,
                        hostRewrite: true,
                        clearUnwritten: true,
                        deferBatchRefresh: true
                    ) is { } refused
                )
                {
                    stopped = $"'{target}' could not be written, so the rename stopped there. {refused}";
                    break;
                }

                written.Add(target);
                replaced += entry.Replaced;
            }

            catch (Exception ex)
            {
                stopped = $"'{target}' could not be written, so the rename stopped there.";
                Log.Error($"renameModule: writing {target} failed", ex);
                break;
            }
        }

        Log.Info($"renameModule: {moduleName} -> {actual}, {replaced} mention(s) in {written.Count} module(s)");
        surface.ShowRenamed(requestId, moduleName, actual, [.. written], replaced, stopped);

        PublishProjects();
        FinishDeferredBatchRefresh();
    }

    /// <summary>
    /// Answers a navigation request from the surface: where the symbol at the caret is declared,
    /// or everywhere in the workbook it is used.
    ///
    /// Every answer names a module of the SHOWN workbook, which is the invariant that makes one
    /// display name right for all of them: the engine resolves within one project and never
    /// across two, because two open workbooks can each hold a Module1 and a Recalculate.
    /// </summary>
    private void OnNavigationRequested(
        int requestId,
        int offset,
        bool references,
        bool includeDeclaration,
        bool excludeReturnAssignments,
        string? namedModule,
        string? namedProject
    )
    {
        var surface = _editorSurface;

        // Named, the question is about that module whichever is showing: a lens clicked in the
        // other half of a split asks before the host has heard that half took the focus.
        var module = namedModule ?? surface?.Module;

        if (surface is null || module is null || _analysis is not { } analysis)
        {
            _editorSurface?.ShowLocations(requestId, []);
            return;
        }

        var namedProjectId = namedModule is null ? null : ProjectIdFromDisplay(namedProject);
        EnsureProjectKnownForSymbols(namedModule is null ? _shownProject : namedProjectId);

        var workbook = namedModule is not null && !string.IsNullOrEmpty(namedProject)
            ? namedProject
            : DisplayFromProjectId(_shownProject);

        _ = Task.Run(async () =>
        {
            SurfaceLocation[] locations = [];

            try
            {
                using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                var answered = await (namedModule is null ? analysis.NavigateAsync(module, offset, references, includeDeclaration, deadline.Token, excludeReturnAssignments) : analysis.NavigateAsync(module, namedProjectId, offset, references, includeDeclaration, deadline.Token, excludeReturnAssignments)).ConfigureAwait(false);

                locations = [.. answered.Select(location => new SurfaceLocation(location.Module, workbook, location.Line, location.Column, location.Length, location.Preview, location.Kind))];

                Log.Info($"{(references ? "references" : "definition")}: {module}@{offset} -> {locations.Length}");
            }

            catch (Exception ex)
            {
                Log.Info($"{(references ? "references" : "definition")}: {module}@{offset} failed ({ex.GetType().Name})");
            }

            surface.RunOnHostThread(() => surface.ShowLocations(requestId, locations));
        });
    }

    /// <summary>
    /// Answers a lens: how many places in its workbook use the symbol at an offset of the named
    /// module, the declaration aside. Addressed by name the way colouring is, because a split
    /// draws lenses in two modules at once. Minus one is a count nobody could give.
    /// </summary>
    private void OnReferenceCountRequested(int requestId, string moduleName, string? projectDisplay, int offset)
    {
        var surface = _editorSurface;

        if (surface is null || _analysis is not { } analysis)
        {
            _editorSurface?.ShowReferenceCount(requestId, -1);
            return;
        }

        var projectId = ProjectIdFromDisplay(projectDisplay);
        EnsureProjectKnownForSymbols(projectId);

        _ = Task.Run(async () =>
        {
            var count = -1;

            try
            {
                using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                var answered = await analysis
                    .CountReferencesAsync(moduleName, projectId, offset, deadline.Token)
                    .ConfigureAwait(false);

                count = answered ?? -1;
                Log.Info($"referenceCount: {moduleName}@{offset} -> {count}");
            }

            catch (Exception ex)
            {
                Log.Info($"referenceCount: {moduleName}@{offset} failed ({ex.GetType().Name})");
            }

            surface.RunOnHostThread(() => surface.ShowReferenceCount(requestId, count));
        });
    }
}
