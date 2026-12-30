using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Engine;

internal sealed partial class AnalysisService : IAsyncDisposable
{
    public async Task<System.Text.Json.JsonElement?> LiveSourceAsync(
        string moduleName,
        bool includeText,
        CancellationToken cancellation
    )
    {
        if (_engine is not { IsRunning: true } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        return await engine
            .LiveSourceAsync(home.ProjectId, moduleName, includeText, cancellation)
            .ConfigureAwait(false);
    }

    /// <summary>True while a second engine process answers the interactive questions (#219).</summary>
    public bool QuickLaneIsUp => _engine is { IsRunning: true, QuickLaneIsUp: true };

    /// <summary>
    /// The quick lane's copy of a module, which is the first lane's or the two have come apart.
    /// Null when there is no quick lane.
    /// </summary>
    public async Task<System.Text.Json.JsonElement?> QuickLaneLiveSourceAsync(
        string moduleName,
        CancellationToken cancellation
    )
    {
        if (_engine is not { IsRunning: true } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        return await engine
            .QuickLaneLiveSourceAsync(home.ProjectId, moduleName, includeText: true, cancellation)
            .ConfigureAwait(false);
    }

    /// <summary>
    /// Asks the engine what can be typed at an offset into a module's live text, or null when
    /// there is no engine or it has not yet seen the module's project.
    ///
    /// With <paramref name="sendSource"/>, the request is about <paramref name="source"/> rather
    /// than the engine's live copy, which it leaves alone: the Immediate line asks about the
    /// module with its line set into it, a text that exists only for the question (#97). The
    /// same flag on hover and call tips.
    /// </summary>
    public async Task<EngineCompletionItem[]?> CompleteAsync(
        string moduleName,
        string source,
        int offset,
        CancellationToken cancellation,
        bool sendSource = false,
        string? triggerCharacter = null,
        string? projectId = null
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if ((projectId is not null ? ResolveNamedHome(moduleName, projectId) : ResolveHome(moduleName)) is not { } home)
        {
            return null;
        }

        var result = await engine
            .CompleteAsync(
                home.ProjectId,
                moduleName,
                home.ModuleType,
                sendSource ? source : null,
                offset,
                cancellation,
                triggerCharacter
            )
            .ConfigureAwait(false);

        return result?.Items;
    }

    /// <summary>
    /// Asks the engine to describe the identifier at an offset into a module's live text, or null
    /// when there is no engine, no address for the module, or nothing under the cursor.
    /// </summary>
    public async Task<EngineHoverPayload?> HoverAsync(
        string moduleName,
        string source,
        int offset,
        CancellationToken cancellation,
        bool sendSource = false,
        string? projectId = null
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if ((projectId is not null ? ResolveNamedHome(moduleName, projectId) : ResolveHome(moduleName)) is not { } home)
        {
            return null;
        }

        var result = await engine
            .HoverAsync(home.ProjectId, moduleName, home.ModuleType, sendSource ? source : null, offset, cancellation)
            .ConfigureAwait(false);

        return result?.Hover;
    }

    /// <summary>
    /// Asks the engine for the quick fixes over a span of a module's live text. Empty when there
    /// is no engine, no address for the module, or nothing on that span can be fixed.
    /// </summary>
    public async Task<EngineCodeAction[]> CodeActionsAsync(
        string moduleName,
        int start,
        int end,
        CancellationToken cancellation,
        string? projectId = null,
        string? declareVariablePosition = null
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return [];
        }

        var resolved = projectId is not null ? ResolveNamedHome(moduleName, projectId) : ResolveHome(moduleName);

        if (resolved is not { } home)
        {
            return [];
        }

        var result = await engine
            .CodeActionsAsync(
                home.ProjectId,
                moduleName,
                home.ModuleType,
                null,
                start,
                end,
                cancellation,
                declareVariablePosition
            )
            .ConfigureAwait(false);

        return result?.Actions ?? [];
    }

    /// <summary>
    /// Asks the engine which of the lightbulb's candidates would go through in a module's live
    /// text. Null when there is no engine, no address for the module, or no answer that lines up
    /// with the candidates - the page then offers none of them, because an entry nobody vouched
    /// for is exactly what the question is asked to prevent.
    /// </summary>
    public async Task<EngineRefactorVerdict[]?> RefactoringsAsync(
        string moduleName,
        EngineRefactorCandidate[] candidates,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .RefactoringsAsync(home.ProjectId, moduleName, home.ModuleType, candidates, cancellation)
            .ConfigureAwait(false);

        // By position or not at all: a short answer would pair a verdict with the wrong entry.
        return result?.Verdicts is { } verdicts && verdicts.Length == candidates.Length ? verdicts : null;
    }

    /// <summary>
    /// Asks the engine where the identifier at an offset is declared, or everywhere in the
    /// workbook it is used. Empty when there is no engine, no address for the module, or nothing
    /// at that offset resolves.
    /// </summary>
    public async Task<EngineLocation[]> NavigateAsync(
        string moduleName,
        int offset,
        bool references,
        bool includeDeclaration,
        CancellationToken cancellation,
        bool excludeReturnAssignments = false
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return [];
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return [];
        }

        var result = await engine
            .NavigateAsync(
                references ? "textDocument/references" : "textDocument/definition",
                home.ProjectId,
                moduleName,
                home.ModuleType,
                offset,
                includeDeclaration,
                cancellation,
                excludeReturnAssignments: excludeReturnAssignments
            )
            .ConfigureAwait(false);

        return result?.Locations ?? [];
    }

    /// <summary>
    /// The same question about a module the asker names rather than the shown one: a lens in the
    /// other half of a split, whose module the host is not showing.
    /// </summary>
    public async Task<EngineLocation[]> NavigateAsync(
        string moduleName,
        string? projectId,
        int offset,
        bool references,
        bool includeDeclaration,
        CancellationToken cancellation,
        bool excludeReturnAssignments = false
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return [];
        }

        if (ResolveNamedHome(moduleName, projectId) is not { } home)
        {
            return [];
        }

        var result = await engine
            .NavigateAsync(
                references ? "textDocument/references" : "textDocument/definition",
                home.ProjectId,
                moduleName,
                home.ModuleType,
                offset,
                includeDeclaration,
                cancellation,
                excludeReturnAssignments: excludeReturnAssignments
            )
            .ConfigureAwait(false);

        return result?.Locations ?? [];
    }

    /// <summary>
    /// How many places in the workbook use the symbol at an offset of a named module, its
    /// declaration and self return-value slot assignments aside (#614). Null when there is no
    /// engine, no address for the module, or no answer, which is a different fact from a symbol
    /// nothing uses.
    /// </summary>
    public async Task<int?> CountReferencesAsync(
        string moduleName,
        string? projectId,
        int offset,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveNamedHome(moduleName, projectId) is not { } home)
        {
            return null;
        }

        var result = await engine
            .NavigateAsync(
                "textDocument/references",
                home.ProjectId,
                moduleName,
                home.ModuleType,
                offset,
                false,
                cancellation,
                waiting: false,
                excludeReturnAssignments: true
            )
            .ConfigureAwait(false);

        return result?.Locations?.Length;
    }

    /// <summary>
    /// Asks the engine what a rename would make of every module in the workbook it touches. Null
    /// when there is no engine or no address for the module, which is a different fact from a
    /// rename the engine refused and said why.
    /// </summary>
    public async Task<(EngineRename Answer, string ProjectId)?> RenameAsync(
        string moduleName,
        int offset,
        string newName,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .RenameAsync(home.ProjectId, moduleName, home.ModuleType, offset, newName, cancellation)
            .ConfigureAwait(false);

        return result is null ? null : (result, home.ProjectId);
    }

    /// <summary>
    /// Asks the engine what lifting the selected lines out of a module would make of it. Null when
    /// there is no engine or no address for the module, which is a different fact from an
    /// extraction the engine refused and said why.
    /// </summary>
    public async Task<(EngineExtractMethod Answer, string ProjectId)?> ExtractMethodAsync(
        string moduleName,
        int startLine,
        int endLine,
        string newName,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .ExtractMethodAsync(home.ProjectId, moduleName, home.ModuleType, startLine, endLine, newName, cancellation)
            .ConfigureAwait(false);

        return result is null ? null : (result, home.ProjectId);
    }

    /// <summary>
    /// Asks the engine what turning a local into a parameter would make of the project. Null when
    /// there is no engine or no address for the module.
    /// </summary>
    public async Task<(EngineIntroduceParameter Answer, string ProjectId)?> IntroduceParameterAsync(
        string moduleName,
        int offset,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .IntroduceParameterAsync(home.ProjectId, moduleName, home.ModuleType, offset, cancellation)
            .ConfigureAwait(false);

        return result is null ? null : (result, home.ProjectId);
    }

    /// <summary>
    /// Asks the engine what moving a procedure into another module would make of the project. Null
    /// when there is no engine or no address for the module.
    /// </summary>
    public async Task<(EngineMoveToModule Answer, string ProjectId)?> MoveToModuleAsync(
        string moduleName,
        int offset,
        string targetModule,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .MoveToModuleAsync(home.ProjectId, moduleName, home.ModuleType, offset, targetModule, cancellation)
            .ConfigureAwait(false);

        return result is null ? null : (result, home.ProjectId);
    }

    /// <summary>
    /// Asks the engine what replacing a local with what it was assigned would make of the module.
    /// Null when there is no engine or no address for the module.
    /// </summary>
    public async Task<(EngineInlineVariable Answer, string ProjectId)?> InlineVariableAsync(
        string moduleName,
        int offset,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .InlineVariableAsync(home.ProjectId, moduleName, home.ModuleType, offset, cancellation)
            .ConfigureAwait(false);

        return result is null ? null : (result, home.ProjectId);
    }

    /// <summary>
    /// Asks the engine what naming the expression over a span would make of the module. Null when
    /// there is no engine or no address for the module.
    /// </summary>
    public async Task<(EngineExtractVariable Answer, string ProjectId)?> ExtractVariableAsync(
        string moduleName,
        int startOffset,
        int endOffset,
        string newName,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .ExtractVariableAsync(
                home.ProjectId,
                moduleName,
                home.ModuleType,
                startOffset,
                endOffset,
                newName,
                cancellation
            )
            .ConfigureAwait(false);

        return result is null ? null : (result, home.ProjectId);
    }

    /// <summary>
    /// Asks the engine what encapsulating one module variable would make of its module. Null when
    /// there is no engine or no address for the module.
    /// </summary>
    public async Task<(EngineEncapsulateField Answer, string ProjectId)?> EncapsulateFieldAsync(
        string moduleName,
        string fieldName,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .EncapsulateFieldAsync(home.ProjectId, moduleName, home.ModuleType, fieldName, cancellation)
            .ConfigureAwait(false);

        return result is null ? null : (result, home.ProjectId);
    }

    /// <summary>
    /// Asks the engine for the stubs a class owes the interfaces it declares. Null when there is no
    /// engine or no address for the module, which is a different fact from an answer the engine
    /// refused and said why.
    /// </summary>
    public async Task<(EngineImplementInterface Answer, string ProjectId)?> ImplementInterfaceAsync(
        string moduleName,
        string? interfaceName,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .ImplementInterfaceAsync(home.ProjectId, moduleName, home.ModuleType, interfaceName, cancellation)
            .ConfigureAwait(false);

        return result is null ? null : (result, home.ProjectId);
    }

    /// <summary>
    /// Asks the engine what renaming a module would make of every module that mentions it. Null
    /// when there is no engine or no address for the module.
    /// </summary>
    public async Task<(EngineRename Answer, string ProjectId)?> RenameModuleAsync(
        string moduleName,
        string? projectId,
        string newName,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveNamedHome(moduleName, projectId) is not { } home)
        {
            return null;
        }

        var result = await engine
            .RenameModuleAsync(home.ProjectId, moduleName, newName, cancellation)
            .ConfigureAwait(false);

        return result is null ? null : (result, home.ProjectId);
    }

    /// <summary>
    /// Asks the engine for the call tip at an offset into a module's live text, or null when
    /// there is no engine, no address for the module, or the caret is not inside a call.
    /// </summary>
    public async Task<EngineSignatureInfo?> SignatureHelpAsync(
        string moduleName,
        string source,
        int offset,
        CancellationToken cancellation,
        bool sendSource = false,
        string? projectId = null
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if ((projectId is not null ? ResolveNamedHome(moduleName, projectId) : ResolveHome(moduleName)) is not { } home)
        {
            return null;
        }

        var result = await engine
            .SignatureHelpAsync(
                home.ProjectId,
                moduleName,
                home.ModuleType,
                sendSource ? source : null,
                offset,
                cancellation
            )
            .ConfigureAwait(false);

        return result?.Signature;
    }

    /// <summary>
    /// Asks the engine what Enter should leave behind, or null when there is no engine, no
    /// address for the module, or nothing is owed.
    /// </summary>
    public async Task<EngineSmartEnter?> SmartEnterAsync(
        string moduleName,
        string source,
        int offset,
        ProductSettings settings,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        return await engine
            .SmartEnterAsync(home.ProjectId, moduleName, home.ModuleType, null, offset, settings, cancellation)
            .ConfigureAwait(false);
    }

    /// <summary>
    /// Asks the engine for the case corrections over a span of a module's live text, or null
    /// when there is no engine or no address for the module.
    /// </summary>
    public async Task<EngineTextEdit[]?> CanonicalCaseAsync(
        string moduleName,
        string source,
        int start,
        int end,
        bool single,
        bool completeHeader,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .CanonicalCaseAsync(
                home.ProjectId,
                moduleName,
                home.ModuleType,
                null,
                start,
                end,
                single,
                completeHeader,
                cancellation
            )
            .ConfigureAwait(false);

        return result?.Edits;
    }

    /// <summary>
    /// Asks the engine for the paired loop-iterator rename after an edit at an offset, or null
    /// when there is no engine or no address for the module.
    /// </summary>
    public async Task<EngineTextEdit[]?> LoopSyncAsync(
        string moduleName,
        string source,
        int offset,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveHome(moduleName) is not { } home)
        {
            return null;
        }

        var result = await engine
            .LoopSyncAsync(home.ProjectId, moduleName, home.ModuleType, null, offset, cancellation)
            .ConfigureAwait(false);

        return result?.Edits;
    }

    /// <summary>
    /// Asks the engine for a module's procedures, or null when there is no engine or no address
    /// for the module. The source is given for the module being edited, null otherwise.
    /// </summary>
    /// <summary>
    /// The objects a module can handle events of, for the code window's Object and Procedure
    /// lists (#101): the module's own object, a form's controls, its WithEvents variables. Null
    /// when there is no engine or no address for the module.
    /// </summary>
    /// <summary>
    /// The objects a module can handle events of (#101), read from <paramref name="source"/>,
    /// the module's text as it stands now; the engine's seeded copy lags a change made outside
    /// the page until the next pass, and a WithEvents line typed a moment ago is not in it.
    /// </summary>
    public async Task<EngineCodeObject[]?> CodeObjectsAsync(
        string moduleName,
        string? projectId,
        string? source,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (ResolveNamedHome(moduleName, projectId) is not { } resolved)
        {
            return null;
        }

        var result = await engine
            .CodeObjectsAsync(resolved.ProjectId, moduleName, resolved.ModuleType, source, cancellation)
            .ConfigureAwait(false);

        return result?.Objects;
    }

    public async Task<EngineOutline?> OutlineFullAsync(
        string moduleName,
        string? projectId,
        string? source,
        CancellationToken cancellation,
        string? moduleType = null
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        // When the caller explicitly provides live VBA source (for example, clicking a module in
        // Explorer or opening an ignored project, #562), outline that text directly without
        // seeding or diagnosing the ignored project.
        if (source is not null)
        {
            var resolved = ResolveNamedHome(moduleName, projectId);
            var targetProject = resolved?.ProjectId ?? projectId ?? "__unseeded__";
            var targetType = moduleType ?? resolved?.ModuleType ?? "standard";
            return await engine
                .OutlineAsync(targetProject, moduleName, targetType, source, cancellation)
                .ConfigureAwait(false);
        }

        if (projectId is { Length: > 0 } && IsKnownProjectIgnored(projectId))
        {
            return null;
        }

        if (ResolveNamedHome(moduleName, projectId) is { } named)
        {
            return await engine
                .OutlineAsync(named.ProjectId, moduleName, named.ModuleType, null, cancellation)
                .ConfigureAwait(false);
        }

        return null;
    }

    public async Task<EngineOutlineProcedure[]?> OutlineAsync(
        string moduleName,
        string? projectId,
        string? source,
        CancellationToken cancellation
    )
    {
        var result = await OutlineFullAsync(moduleName, projectId, source, cancellation).ConfigureAwait(false);

        return result?.Procedures;
    }

    /// <summary>
    /// Asks the engine to colour a module: which identifiers name types, which kind of type each
    /// names, and which are host globals nothing has shadowed. Empty when there is no engine or
    /// no address for the module.
    /// </summary>
    public async Task<EngineSemanticToken[]?> SemanticTokensAsync(
        string moduleName,
        string? projectId,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        // Addressed by name rather than taken from the shown module, the way the outline is: a
        // split shows two modules at once and the editor asks about both, so answering only for
        // whichever is host-active would leave one half of the split plainly coloured.
        if (ResolveNamedHome(moduleName, projectId) is not { } resolved)
        {
            return null;
        }

        /*
         * THE SAME TEXT COLOURS THE SAME WAY, so it is only coloured once.
         *
         * The editor re-queries a model's tokens on every edit and whenever the analysis says
         * something moved, and activating a tab asks twice on its own. On a 64,802-line module
         * that was 60-70ms of analyzer each time, for a module nobody had touched - and the pipe
         * serves one call at a time, so it was also 60-70ms in front of whatever the developer
         * was waiting for (measured 2026-08-21).
         *
         * Two numbers say the answer still holds: the generation the project was last seeded at,
         * which moves whenever the engine is re-taught the project, and how many live edits the
         * engine has been told about for this module, which moves on every keystroke that
         * reaches it. Nothing else can change what the colouring would be.
         */
        var key = TokenKey(resolved.ProjectId, moduleName);
        var generation = _seededGenerations.TryGetValue(resolved.ProjectId, out var liveGen)
            ? liveGen
            : (_seeded.TryGetValue(resolved.ProjectId, out var seeded) ? seeded.Generation : 0);
        var liveVersion = _liveVersions.TryGetValue(key, out var version) ? version : 0;

        if (_colouring.TryGetValue(key, out var had) && had.Generation == generation && had.LiveVersion == liveVersion)
        {
            return had.Tokens;
        }

        var result = await engine
            .SemanticTokensAsync(resolved.ProjectId, moduleName, resolved.ModuleType, null, cancellation)
            .ConfigureAwait(false);

        // A refusal is not an answer: returning null tells the caller to keep what is already
        // painted rather than stripping colouring from a module whose request was refused.
        if (result is null)
        {
            return null;
        }

        var tokens = result.Tokens ?? [];
        _colouring.AddOrUpdate(
            key,
            (generation, liveVersion, tokens),
            (_, existing) => (generation > existing.Generation
                || (generation == existing.Generation && liveVersion >= existing.LiveVersion))
                ? (generation, liveVersion, tokens)
                : existing
        );
        return tokens;
    }

    /// <summary>
    /// Addresses a module the surface may not be showing. An explicit project is the whole
    /// answer; a bare name lets the module's own home stand even while another project is shown.
    /// </summary>
    private (string ProjectId, string ModuleType)? ResolveNamedHome(string moduleName, string? projectId)
    {
        if (string.IsNullOrEmpty(projectId))
        {
            return ResolveHome(moduleName, aboutShownModule: false);
        }

        if (IsIgnoredWithoutSymbols(projectId))
        {
            return null;
        }

        if (_moduleHomes.TryGetValue(moduleName, out var candidates))
        {
            foreach (var candidate in candidates)
            {
                if (string.Equals(candidate.ProjectId, projectId, StringComparison.OrdinalIgnoreCase))
                {
                    return candidate;
                }
            }
        }

        return (projectId, "standard");
    }

    private void SetModuleHomes(string projectId, EngineModule[] modules)
    {
        var rehomed = new Dictionary<string, List<(string ProjectId, string ModuleType)>>(
            _moduleHomes.Count,
            StringComparer.OrdinalIgnoreCase
        );

        foreach (var (name, homes) in _moduleHomes)
        {
            var kept = homes
                .Where(h => !string.Equals(h.ProjectId, projectId, StringComparison.OrdinalIgnoreCase))
                .ToList();

            if (kept.Count > 0)
            {
                rehomed[name] = kept;
            }
        }

        foreach (var module in modules)
        {
            if (!rehomed.TryGetValue(module.ModuleName, out var list))
            {
                rehomed[module.ModuleName] = list = [];
            }

            list.Add((projectId, module.Type));
        }

        _moduleHomes = rehomed;
    }

    private void RemoveModuleHomes(string projectId)
    {
        var pruned = new Dictionary<string, List<(string ProjectId, string ModuleType)>>(
            _moduleHomes.Count,
            StringComparer.OrdinalIgnoreCase
        );

        foreach (var (name, homes) in _moduleHomes)
        {
            var kept = homes
                .Where(h => !string.Equals(h.ProjectId, projectId, StringComparison.OrdinalIgnoreCase))
                .ToList();

            if (kept.Count > 0)
            {
                pruned[name] = kept;
            }
        }

        _moduleHomes = pruned;
    }

    /// <summary>
    /// Finds text across the engine's modules. Null when there is no engine to ask; an engine
    /// that answers nothing answers an empty result, which is a different fact.
    /// </summary>
    public async Task<EngineSearchResult?> SearchAsync(
        string scope,
        string? projectId,
        string? module,
        string query,
        bool matchCase,
        bool wholeWord,
        bool regex,
        bool codeOnly,
        bool preserveCase,
        string? replacement,
        CancellationToken cancellation
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (projectId is { Length: > 0 } && IsKnownProjectIgnored(projectId))
        {
            return null;
        }

        return await engine
            .SearchAsync(
                scope,
                projectId,
                module,
                query,
                matchCase,
                wholeWord,
                regex,
                codeOnly,
                preserveCase,
                replacement,
                cancellation
            )
            .ConfigureAwait(false);
    }

    /// <summary>
    /// Reads the projects on the host thread, which owns them, and hands the snapshots back to
    /// this pool thread. Null when the read could not be run - the session is between surfaces,
    /// or the host thread never answered - and the pass is abandoned rather than served stale:
    /// whatever prompted it will prompt again.
    /// </summary>
    private async Task<List<ProjectSnapshot>?> ReadProjectsAsync(int generation)
    {
        var read = new TaskCompletionSource<List<ProjectSnapshot>>(TaskCreationOptions.RunContinuationsAsynchronously);

        void ReadOnHost()
        {
            try
            {
                var clock = System.Diagnostics.Stopwatch.StartNew();
                var snapshots = ProjectReader.ReadAll(_editor, generation);
                var overlay = DeferredSourceOverlay;
                clock.Stop();
                long chars = 0;
                var components = 0;

                foreach (var snapshot in snapshots)
                {
                    components += snapshot.Modules.Length;

                    for (var m = 0; m < snapshot.Modules.Length; m++)
                    {
                        var mod = snapshot.Modules[m];

                        if (overlay?.Invoke(mod.ModuleName, snapshot.DisplayName) is { } deferredText)
                        {
                            mod = mod with { Source = deferredText };
                            snapshot.Modules[m] = mod;
                        }

                        chars += mod.Source.Length;
                    }
                }

                PerfCounters.HostRead(clock.ElapsedMilliseconds, chars, components, 0);
                read.TrySetResult(snapshots);
            }

            catch (Exception ex)
            {
                read.TrySetException(ex);
            }
        }

        // At start-up the engine can finish connecting a beat before the surface - and its
        // host-thread door - exists, so a declined marshal is retried rather than answered by
        // reading from the wrong thread, which is exactly the call this method exists to end.
        for (
            var attempt = 0;
            ;
            attempt++
        )
        {
            if (HostMarshal is { } marshal && marshal(ReadOnHost))
            {
                break;
            }

            if (attempt >= 40)
            {
                return null;
            }

            await Task
                .Delay(250, _stoppingToken)
                .ConfigureAwait(false);
        }

        // Bounded, because the door can also drop its action silently when the surface dies
        // between accept and tick, and a pass that waits forever would sit on nothing. Give
        // 20s so a co-installed VBE add-in parsing on startup (such as Rubberduck) does not
        // spuriously starve the initial project snapshot (#567).
        try
        {
            return await read.Task
                .WaitAsync(TimeSpan.FromSeconds(20), _stoppingToken)
                .ConfigureAwait(false);
        }

        catch (TimeoutException)
        {
            return null;
        }
    }

    private async Task AnalyseEverythingAsync()
    {
        var engine = _engine;

        if (engine is null)
        {
            return;
        }

        var generation = Interlocked.Increment(ref _generation);
        var snapshots = await ReadProjectsAsync(generation).ConfigureAwait(false);

        if (snapshots is null)
        {
            Log.Info($"engine: generation {generation} could not read the projects, pass abandoned");

            // Under heavy startup load from another VBE add-in (such as Rubberduck parsing on the
            // host STA thread), the initial host-thread snapshot can time out before any pass has
            // ever succeeded. Schedule a bounded retry so References and Definitions recover (#576).
            if (
                !HasCompletedPass
                && !_stoppingToken.IsCancellationRequested
                && Interlocked.Increment(ref _abandonedInitialPasses) <= 3
            )
            {
                var retryAttempt = Volatile.Read(ref _abandonedInitialPasses);
                Log.Info($"engine: scheduling delayed initial pass retry {retryAttempt} of 3");
                _ = Task.Run(async () =>
                {
                    try
                    {
                        await Task
                            .Delay(3000, _stoppingToken)
                            .ConfigureAwait(false);

                        if (!HasCompletedPass && !_stoppingToken.IsCancellationRequested)
                        {
                            Reanalyse();
                        }
                    }

                    catch (OperationCanceledException) { }
                });
            }

            return;
        }

        Log.Info($"engine: analysing {snapshots.Count} project(s) at generation {generation}");

        var factTypes = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
        var factProcedures = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);

        /*
         * EVERY PROJECT'S FINDINGS, PUBLISHED ONCE, AT THE END OF THE PASS.
         *
         * This used to publish per project, from inside the loop, and only when that project had
         * something to say. Two defects lived in that, and both were user-facing.
         *
         * A PROJECT THAT GOES CLEAN SAID NOTHING, so the last non-empty set stood forever: fixing
         * the last error in a workbook left it on screen, pointing at a line that no longer held
         * it. Found by asking `problems()` about a module whose text had been restored and being
         * told it still called Close with an argument it does not contain (2026-08-07).
         *
         * AND THE RECEIVER REPLACES, so with two workbooks open the second project's findings
         * wiped the first's. One workbook and that is invisible; two, which is a supported state,
         * and half the errors vanish depending on which was analysed last.
         *
         * One list, one publish, unconditional. An empty list is the message that clears.
         */
        var everything = new List<Finding>();
        var analysed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        // A referenced project before the ones that reference it, so that by the time a workbook
        // is asked whether anything moved, its library has already been seeded by this pass.
        var ordered = InReferenceOrder(snapshots);
        var byId = new Dictionary<string, ProjectSnapshot>(ordered.Count, StringComparer.OrdinalIgnoreCase);
        var byProjectName = new Dictionary<string, List<ProjectSnapshot>>(StringComparer.OrdinalIgnoreCase);

        foreach (var s in ordered)
        {
            _projectMeta[s.ProjectId] = (s.DisplayName, s.ProjectName);
            byId[s.ProjectId] = s;

            if (s.ProjectName is { Length: > 0 } pName)
            {
                if (!byProjectName.TryGetValue(pName, out var list))
                {
                    byProjectName[pName] = list = [];
                }

                list.Add(s);
            }
        }

        var referencedByActive = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void MarkReferencedDependencies(ProjectSnapshot source)
        {
            if (source.ReferenceProjects is not { Length: > 0 } refs)
            {
                return;
            }

            foreach (var reference in refs)
            {
                ProjectSnapshot? target = null;

                if (reference.ProjectId is { Length: > 0 } refId)
                {
                    byId.TryGetValue(refId, out target);
                }

                else if (
                    reference.Name is { Length: > 0 } refName
                    && byProjectName.TryGetValue(refName, out var matches)
                    && matches.Count == 1
                )
                {
                    target = matches[0];
                }

                if (target is not null && referencedByActive.Add(target.ProjectId))
                {
                    MarkReferencedDependencies(target);
                }
            }
        }

        foreach (var s in ordered)
        {
            if (!IsProjectIgnored(s.ProjectId, s.DisplayName, s.ProjectName))
            {
                MarkReferencedDependencies(s);
            }
        }

        foreach (var snapshot in ordered)
        {
            var ignored = IsProjectIgnored(snapshot.ProjectId, snapshot.DisplayName, snapshot.ProjectName);
            var neededForSymbols = referencedByActive.Contains(snapshot.ProjectId)
                || string.Equals(PreferredProject, snapshot.ProjectId, StringComparison.OrdinalIgnoreCase)
                || _symbolWantedProjects.ContainsKey(snapshot.ProjectId);

            if (ignored && !neededForSymbols)
            {
                SetModuleHomes(snapshot.ProjectId, snapshot.Modules);
                Log.Verbose($"engine: {snapshot.ProjectId} is ignored, skipping analysis");
                continue;
            }

            analysed.Add(snapshot.ProjectId);
            // ONE PROJECT'S FAILURE IS ONE PROJECT'S. A pass that threw part way through
            // published nothing at all and recorded nothing, so the panes kept the findings they
            // already had and the next pass began again from the same place - the analyzer, from
            // where the developer sits, simply stopped (2026-08-21). What a project that cannot be
            // analysed loses is its own findings, and even those stand: what was last known about
            // it is carried into this pass rather than cleared, because a workbook that failed to
            // analyse has not been shown to be clean.
            // What this project last analysed to, read before the try so the catch below can
            // stand on it: a project that fails keeps what was last known about it.
            var held = _seeded.TryGetValue(snapshot.ProjectId, out var was) ? was : null;

            try
            {
                /*
                 * A PROJECT WHOSE TEXT HAS NOT MOVED IS LEFT ALONE.
                 *
                 * A pass re-seeded every project and then analysed every module of it, every time,
                 * however little had changed. Adding one comment line to a 109-line module cost six
                 * analyses and 476ms, of which 446ms was re-deriving findings for four modules that
                 * were byte-identical to the ones already on screen (measured on the perf fixture,
                 * 2026-08-08). The analyzer scales sub-linearly but it does not scale to free, and
                 * the pipe serves one request at a time, so that work is also 476ms during which a
                 * completion in another module waits. It was measured at 332ms.
                 *
                 * Sources compared rather than a generation counted, because the counter says a pass
                 * happened and the sources say whether anything came of it. Most passes come from
                 * gestures that write nothing back.
                 */
                // The policy is part of the freshness: findings computed under an older set of
                // rule overrides are findings about a policy nobody holds any more, however
                // unchanged the text is. Snapshot edition and overrides together before diagnosing
                // so a concurrent settings change cannot stamp old-policy findings with a new edition.
                var policyEdition = Volatile.Read(ref _policyEdition);
                var severityOverrides = _severityOverrides;

                if (
                    held is not null
                        && held.PolicyEdition == policyEdition
                        && string.Equals(held.References, ReferenceSeedOf(snapshot), StringComparison.Ordinal)
                        && SameSeed(held.Seeds, snapshot.Modules)
                )
                {
                    // The homes map is not rebuilt either: it is derived from the module set, and
                    // the comparison above has just established that the module set is the same.
                    factTypes.UnionWith(held.Types ?? []);
                    factProcedures.UnionWith(held.Procedures ?? []);

                    if (!ignored)
                    {
                        everything.AddRange(held.Findings);
                    }

                    _openProjects.TryAdd(snapshot.ProjectId, 0);

                    if (ignored)
                    {
                        Log.Verbose($"engine: {snapshot.ProjectId} is ignored (referenced dependency) and unchanged");
                    }

                    else
                    {
                        Log.Verbose(
                            $"engine: {snapshot.ProjectId} is unchanged, so its {held.Findings.Count} finding(s) stand"
                        );
                    }

                    continue;
                }

                // The text moved, and the whole project's sources are in hand: the one moment
                // auto-rediscovery needs, at no read of its own.
                if (!ignored)
                {
                    try
                    {
                        SnapshotObserved?.Invoke(snapshot.ProjectId, snapshot.Modules);
                    }

                    catch (Exception ex)
                    {
                        Log.Warn($"engine: a snapshot observer failed, {ex.Message}");
                    }
                }

                // Build COM type-library models on this background pool thread rather than the
                // Office STA host thread, and only when the project actually needs re-seeding.
                var referenceLibraries = snapshot.References is { Length: > 0 } refs
                    ? ReferenceTypeLibraryModels.For(refs)
                    : null;

                var opened = await engine
                    .OpenProjectAsync(
                        snapshot.ProjectId,
                        snapshot.Generation,
                        snapshot.Modules,
                        snapshot.ConditionalConstants,
                        snapshot.ReferenceGuids,
                        referenceLibraries,
                        snapshot.ReferenceNames,
                        snapshot.ProjectName,
                        snapshot.ReferenceProjects,
                        snapshot.Designs?.Path,
                        _stoppingToken
                    )
                    .ConfigureAwait(false);

                if (opened is null)
                {
                    // The engine refused or dropped project/open; do not waste N DiagnoseAsync calls
                    // or wipe previously published findings for this project.
                    _seeded.TryRemove(snapshot.ProjectId, out _);

                    if (held is not null)
                    {
                        if (!ignored)
                        {
                            everything.AddRange(held.Findings);
                        }

                        factTypes.UnionWith(held.Types);
                        factProcedures.UnionWith(held.Procedures);
                    }

                    Log.Warn($"engine: {snapshot.ProjectId} did not open cleanly, so the next pass will do it again");
                    continue;
                }

                _seededGenerations[snapshot.ProjectId] = snapshot.Generation;
                // An answer without its word lists is still an answer. They arrive as arrays and
                // a missing one deserialises to null, which SortedSet.UnionWith throws on - and
                // the throw took the whole pass with it, so the Problems pane kept the findings
                // it had and never moved again (2026-08-21; the pipe was handing out the wrong
                // call's answers, which is fixed in EngineClient, but a pass must survive a
                // strange answer rather than end the session's analysis).
                factTypes.UnionWith(opened.Types ?? []);
                factProcedures.UnionWith(opened.Procedures ?? []);

                _openProjects.TryAdd(snapshot.ProjectId, 0);

                // This project's homes, rebuilt into a fresh map and swapped in whole: readers
                // snapshot the reference, and a name shared across workbooks keeps every home it
                // has rather than the last writer's.
                SetModuleHomes(snapshot.ProjectId, snapshot.Modules);
                PruneModuleCaches(
                    snapshot.ProjectId,
                    snapshot.Modules
                        .Select(m => m.ModuleName.ToLowerInvariant())
                        .ToHashSet(StringComparer.Ordinal)
                );

                if (ignored)
                {
                    Log.Info($"engine: {snapshot.ProjectId} opened for symbols (ignored; diagnostics skipped)");
                    _seeded[snapshot.ProjectId] = new SeededProject(
                        snapshot.Generation,
                        snapshot.Modules.ToDictionary(m => m.ModuleName, SeedOf, StringComparer.Ordinal),
                        [],
                        opened.Types ?? [],
                        opened.Procedures ?? [],
                        policyEdition,
                        ReferenceSeedOf(snapshot)
                    );
                    _seedEditions[snapshot.ProjectId] = Interlocked.Increment(ref _seedEdition);
                    continue;
                }

                var findings = new List<Finding>();

                // Every module answered, or this pass does not get to say what the project looks like.
                // A single module that the engine declined leaves a hole in `findings`, and recording
                // a hole as the project's state means the next pass compares sources, finds them
                // unchanged, skips, and republishes the hole. Forever: nothing would ever ask again.
                var complete = true;

                foreach (var module in snapshot.Modules)
                {
                    // NO CARET, deliberately, and it is what lets this be free for the module the
                    // developer is editing. The live analysis has already answered about that text
                    // WITH a caret, and the engine serves a caret-less request from a caret-carrying
                    // answer for the same text. Sending one here would only narrow that.
                    // TIMED PER MODULE. The pass asks about every module of a project whose text
                    // moved, and which of those answers is expensive is not visible in a
                    // per-method counter - it took a round of guessing to find that one module
                    // was costing most of a pass while the rest were free (2026-08-21).
                    var asking = System.Diagnostics.Stopwatch.StartNew();
                    var result = await engine
                        .DiagnoseAsync(
                            snapshot.ProjectId,
                            snapshot.Generation,
                            module.ModuleName,
                            module.Type,
                            null,
                            _stoppingToken,
                            severityOverrides: severityOverrides
                        )
                        .ConfigureAwait(false);
                    asking.Stop();

                    if (asking.ElapsedMilliseconds >= 50)
                    {
                        Log.Verbose(
                            $"engine: {module.ModuleName} took {asking.ElapsedMilliseconds}ms to diagnose ({module.Source.Length} character(s))"
                        );
                    }

                    if (result is null)
                    {
                        complete = false;
                        continue;
                    }

                    if (result.Diagnostics.Length == 0)
                    {
                        continue;
                    }

                    findings.AddRange(
                        Convert(snapshot.ProjectId, module.ModuleName, module.Source, result.Diagnostics)
                    );
                }

                Log.Info($"engine: {snapshot.ProjectId} produced {findings.Count} finding(s)");

                // Recorded only now, with the generation this project was actually seeded at: a pass
                // that seeds nothing must leave the old number standing, because that is the number
                // the engine will still answer to.
                //
                // And only when every module answered. Recording a partial pass would let the next
                // pass skip unchanged sources and republish a hole forever.
                if (complete)
                {
                    everything.AddRange(findings);
                    _seeded[snapshot.ProjectId] = new SeededProject(
                        snapshot.Generation,
                        snapshot.Modules.ToDictionary(m => m.ModuleName, SeedOf, StringComparer.Ordinal),
                        findings,
                        opened.Types ?? [],
                        opened.Procedures ?? [],
                        policyEdition,
                        ReferenceSeedOf(snapshot)
                    );
                    _seedEditions[snapshot.ProjectId] = Interlocked.Increment(ref _seedEdition);
                }

                else
                {
                    // Nothing recorded, so the next pass re-seeds rather than trusting this one.
                    // Preserve the last complete findings so a partial failure does not clear Problems.
                    _seeded.TryRemove(snapshot.ProjectId, out _);

                    if (held is not null)
                    {
                        everything.AddRange(held.Findings);
                    }

                    Log.Warn(
                        $"engine: {snapshot.ProjectId} did not analyse cleanly, so the next pass will do it again"
                    );
                }
            }

            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                Log.Error($"engine: {snapshot.ProjectId} could not be analysed; the pass carries on without it", ex);

                // Not recorded as seeded, so the next pass reads it again from scratch.
                _seeded.TryRemove(snapshot.ProjectId, out _);

                if (!ignored && held is not null)
                {
                    everything.AddRange(held.Findings);
                }
            }
        }

        // Unconditional, and after every project has been read: an empty list is not "nothing to
        // say", it is "there is nothing wrong any more", which is the only thing that clears a
        // finding the developer has just fixed.
        FindingsReady?.Invoke(everything);

        // Projects the pass no longer saw are gone - closed workbooks, or a save-as that gave
        // the workbook a new identity. The engine forgets them so their modules stop answering,
        // and the homes map drops their entries so a shared name stops offering a dead address.
        var present = new HashSet<string>(snapshots.Select(s => s.ProjectId), StringComparer.OrdinalIgnoreCase);

        // WHICH FILES ARE OPEN, once a pass. This loop is the only thing in the product that
        // looks at the whole project list on its own: everything else republishes the tree
        // because the developer did something to it, and a workbook opened or closed in the
        // host is not something the developer did in here. Without this signal a closed file's
        // modules sat in the tree, and its tests in the Tests pane, until an unrelated pane
        // change happened to refresh them (the owner, 2026-08-20: "if files open/close ...
        // will the drop downs auto update?").
        try
        {
            ProjectsObserved?.Invoke(present);
        }

        catch (Exception ex)
        {
            Log.Warn($"analysis: the open-project signal was not taken, {ex.Message}");
        }

        foreach (var known in _openProjects.Keys)
        {
            if (!analysed.Contains(known) && _openProjects.TryRemove(known, out _))
            {
                // Forgotten here too, or a workbook closed and reopened would be judged unchanged
                // against the sources of the session before it and never seeded again.
                _seeded.TryRemove(known, out _);
                _seededGenerations.TryRemove(known, out _);
                _seedEditions.TryRemove(known, out _);
                PruneModuleCaches(known);

                try
                {
                    await engine
                        .CloseProjectAsync(known, _stoppingToken)
                        .ConfigureAwait(false);
                    Log.Info($"engine: {known} is no longer open, closed");
                }

                catch (Exception ex)
                {
                    Log.Info($"engine: {known} could not be closed ({ex.GetType().Name})");
                }

                if (!present.Contains(known))
                {
                    _projectMeta.TryRemove(known, out _);
                    RemoveModuleHomes(known);
                }
            }
        }

        foreach (var tracked in _projectMeta.Keys)
        {
            if (!present.Contains(tracked))
            {
                _projectMeta.TryRemove(tracked, out _);
                _symbolWantedProjects.TryRemove(tracked, out _);
                RemoveModuleHomes(tracked);
            }
        }

        foreach (var wanted in _symbolWantedProjects.Keys)
        {
            if (!present.Contains(wanted))
            {
                _symbolWantedProjects.TryRemove(wanted, out _);
            }
        }

        Volatile.Write(ref _hasCompletedPass, 1);
        Volatile.Write(ref _abandonedInitialPasses, 0);

        // After every project has been seeded, so the tokenizer's word lists describe them all.
        LanguageFactsReady?.Invoke([.. factTypes], [.. factProcedures]);
    }

    /// <summary>
    /// Turns the engine's findings into lines and columns.
    ///
    /// The engine sends both: the span in offsets, and the same span already converted against the
    /// text it analysed. Its conversion is the one to trust. A request that carries no source
    /// leaves the engine to choose between its live copy of the module and its seeded one, and
    /// that choice is invisible from here, so converting the offsets against <paramref name="source"/>
    /// is right only when the two texts happen to agree. Formatting a module was the reliable way
    /// to prove they need not: the page had the formatted text and the editor still held the
    /// original, so the engine measured a finding in one and this measured it in the other, and a
    /// squiggle six columns left of its word stayed there until the module was written back.
    ///
    /// <paramref name="source"/> is still the fallback, for an engine too old to send positions.
    /// The line index behind it is built once per module rather than per finding: converting an
    /// offset needs to know where every line starts, and rebuilding that for each of several
    /// hundred findings turns a linear pass into a quadratic one.
    /// </summary>
    private static IEnumerable<Finding> Convert(
        string projectId,
        string moduleName,
        string source,
        EngineDiagnostic[] diagnostics
    )
    {
        int[]? lineStarts = null;

        foreach (var diagnostic in diagnostics)
        {
            int startLine, startColumn, endLine, endColumn;

            if (diagnostic.At is { } at)
            {
                (startLine, startColumn) = (at.StartLine, at.StartColumn);
                (endLine, endColumn) = (at.EndLine, at.EndColumn);
            }

            else
            {
                lineStarts ??= TextPositions.LineStarts(source);
                (startLine, startColumn) = TextPositions.ToLineColumn(lineStarts, diagnostic.Span.Start);
                (endLine, endColumn) = TextPositions.ToLineColumn(lineStarts, diagnostic.Span.End);
            }

            yield return new Finding(
                moduleName,
                diagnostic.Code,
                diagnostic.Message,
                diagnostic.Severity,
                startLine,
                startColumn,
                endLine,
                endColumn,
                projectId,
                diagnostic.Tag
            );
        }
    }

    /// <summary>
    /// A project's references as one comparable string. Order is kept rather than sorted: the
    /// VBE holds references in an order the developer can change, and the analyzer resolves a
    /// name against them in that order, so a reorder is a real change to compare.
    /// </summary>
    private string ReferenceSeedOf(ProjectSnapshot snapshot) =>
        (snapshot.ReferenceGuids is null ? string.Empty : string.Join('\u0000', snapshot.ReferenceGuids))
            // The names too: a broken reference changes them and not the GUIDs, and a project whose
            // references could not all be read (null) is a different seed from one that read none.
            + '\u0001'
            + (snapshot.ReferenceNames is null ? "?" : string.Join('\u0000', snapshot.ReferenceNames))
            + '\u0001'
            + (snapshot.ProjectName ?? "?")
            // And which of them are projects, and which file each one is: re-pointing a reference
            // at another copy of the library changes neither its name nor any GUID.
            //
            // AND WHICH SEEDING OF EACH ONE. What a referenced project offers is read from its own
            // modules, so its text moving is this project's findings moving. "-" is a project that
            // is not open here, which is a different answer from any seeding of it.
            + '\u0001'
            + (snapshot.ReferenceProjects is null
                ? string.Empty
                : string.Join(
                    '\u0000',
                    snapshot.ReferenceProjects.Select(
                        one => $"{one.Name}={one.ProjectId}@"
                            + (one.ProjectId is { } id && _seedEditions.TryGetValue(id, out var edition)
                                ? edition.ToString()
                                : "-")
                    )
                ))
            // And, in Access, the database the forms are read from, as it stood: a form's design
            // saved with one more control is a new answer to `Me.` with no module's text moved (#240).
            + '\u0001'
            + (snapshot.Designs is { } designs ? $"{designs.Path}@{designs.Stamp}" : string.Empty)
            // Project conditional compilation arguments (#277) change which `#If` branches are live.
            + '\u0001'
            + (snapshot.ConditionalConstants ?? string.Empty);

    /// <summary>
    /// The pass's projects with every referenced project ahead of the ones that reference it,
    /// and otherwise in the order they were read, which is the order with no project references
    /// at all. The VBE refuses a circular reference; one that turned up anyway is left in place
    /// rather than looped on.
    /// </summary>
    private static List<ProjectSnapshot> InReferenceOrder(List<ProjectSnapshot> snapshots)
    {
        var ordered = new List<ProjectSnapshot>(snapshots.Count);

        if (snapshots.All(one => one.ReferenceProjects is null))
        {
            ordered.AddRange(snapshots);
            return ordered;
        }

        var byId = new Dictionary<string, ProjectSnapshot>(StringComparer.OrdinalIgnoreCase);

        foreach (var snapshot in snapshots)
        {
            byId[snapshot.ProjectId] = snapshot;
        }

        var placed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void Place(ProjectSnapshot snapshot)
        {
            // Marked before its references are walked, which is what ends a cycle.
            if (!placed.Add(snapshot.ProjectId))
            {
                return;
            }

            foreach (var reference in snapshot.ReferenceProjects ?? [])
            {
                if (reference.ProjectId is { } id && byId.TryGetValue(id, out var referenced))
                {
                    Place(referenced);
                }
            }

            ordered.Add(snapshot);
        }

        foreach (var snapshot in snapshots)
        {
            Place(snapshot);
        }

        return ordered;
    }

    /// <summary>
    /// Whether a project's modules are exactly what it was last seeded with: same names, same
    /// text, same designer control lists, none added, none gone.
    ///
    /// Ordinal on both deliberately. Case matters in a module's source, and two sources that
    /// differ only in case are two different programs. It matters in the NAME too, for a smaller
    /// reason: the language resolves names case-insensitively, but the engine is seeded with the
    /// spelling the host reports and hands that spelling back in completions and hovers. A module
    /// renamed from `helpers` to `Helpers` has changed nothing the analyzer will complain about
    /// and everything about how its name is offered, so it is a reseed.
    ///
    /// The CONTROL LIST is part of the seed, so it is part of the sameness. This compared only
    /// sources until 2026-08-19, and a designer apply changes what the seed carries without
    /// touching one: a control removed from a form kept resolving - completion, diagnostics and
    /// paint all serving the ghost - until some unrelated module write happened to reseed.
    /// </summary>
    private static bool SameSeed(Dictionary<string, string> seeded, EngineModule[] now)
    {
        if (seeded.Count != now.Length)
        {
            return false;
        }

        foreach (var module in now)
        {
            if (
                !seeded.TryGetValue(module.ModuleName, out var was)
                || !string.Equals(was, SeedOf(module), StringComparison.Ordinal)
            )
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// What one module seeds the engine with, flattened for the sameness gate: the source, and
    /// the designer's control list when the module carries one. Null and empty stay DISTINCT -
    /// an unread designer proves nothing while a read-and-empty one proves absence
    /// (xlide_vscode#26) - so flipping between the two is a reseed as well.
    /// </summary>
    private static string SeedOf(EngineModule module)
    {
        if (
            module.ImplicitMembers is null
            && module.PredeclaredId is null
            && module.DocumentType is null
            && module.Exposed is null
            && module.UserMemIds is null
            && string.Equals(module.Type, "standard", StringComparison.Ordinal)
        )
        {
            return module.Source;
        }

        var seed = new System.Text.StringBuilder(module.Source.Length + 48)
            .Append(module.Source)
            .Append('\0');

        if (module.ImplicitMembers is { } members)
        {
            seed.Append('!');

            foreach (var member in members)
            {
                seed
                    .Append(member.Name)
                    .Append(':')
                    .Append(member.Type)
                    .Append(';');
            }
        }

        else
        {
            seed.Append('?');
        }

        // A class whose default-instance answer arrives - which is what a SAVE does, since the
        // flag is read from the saved file - has changed what the analyzer will say about every
        // bare use of its name, without a character of its source moving. Folded in so the pass
        // that notices is this one rather than whichever unrelated edit reseeds next.
        seed
            .Append('\0')
            .Append(module.PredeclaredId switch
            {
                true => '1',
                false => '0',
                null => '?'
            });

        // And what a document module derives from, which decides which declarations clash with
        // its host class: a sheet classified on a later pass than it was first seeded is a reseed.
        seed
            .Append('\0')
            .Append(module.DocumentType ?? "?");

        // Module kind and VB_Exposed visibility (#207) also affect analysis without text changes.
        seed
            .Append('\0')
            .Append(module.Type ?? string.Empty);
        seed
            .Append('\0')
            .Append(module.Exposed switch
            {
                true => '1',
                false => '0',
                null => '?'
            });

        if (module.UserMemIds is { Length: > 0 } userMemIds)
        {
            seed.Append('\0');

            foreach (var entry in userMemIds)
            {
                seed
                    .Append(entry.Member)
                    .Append('=')
                    .Append(entry.Id)
                    .Append(';');
            }
        }

        return seed.ToString();
    }

    /// <summary>
    /// Analyses one module's live text, with the caret so the engine holds back the transient
    /// complaints of an expression mid-edit. Null when there is no engine, no address for the
    /// module, or the engine has not been seeded yet.
    /// </summary>
    /// <summary>Raised, off the host thread, when the engine says it holds no mirror of a module the
    /// surface is analysing: the surface sends it the text again.</summary>
    public Action<string, string>? LiveMirrorMissing { get; set; }

    public async Task<IReadOnlyList<Finding>?> DiagnoseLiveAsync(
        string moduleName,
        string source,
        int caretOffset,
        CancellationToken cancellation,
        string? projectId = null
    )
    {
        if (RequireRunningEngine() is not { } engine)
        {
            return null;
        }

        if (IsKnownProjectIgnored(projectId is { Length: > 0 } ? projectId : PreferredProject))
        {
            return [];
        }

        if (ResolveNamedHome(moduleName, projectId) is not { } home)
        {
            return null;
        }

        if (IsKnownProjectIgnored(home.ProjectId))
        {
            return [];
        }

        // This project's own generation, not the last one any project was seeded at. The single
        // field this replaced was right only while every pass re-seeded everything, and it was
        // wrong the moment two passes overlapped: the engine answered "send project/open first"
        // and the module went unsquiggled until the next pause. Seen 20 times in one session.
        int generation;

        if (_seededGenerations.TryGetValue(home.ProjectId, out var liveGen))
        {
            generation = liveGen;
        }

        else if (_seeded.TryGetValue(home.ProjectId, out var seeded))
        {
            generation = seeded.Generation;
        }

        else
        {
            return null;
        }

        try
        {
            var result = await engine
                .DiagnoseAsync(
                    home.ProjectId,
                    generation,
                    moduleName,
                    home.ModuleType,
                    null,
                    cancellation,
                    caretOffset,
                    _severityOverrides
                )
                .ConfigureAwait(false);

            // An engine that holds no mirror of the module answered from the workbook's text as
            // its last pass read it, and drops every edit until it is sent the text again (#105).
            if (result?.LiveHeld == false)
            {
                LiveMirrorMissing?.Invoke(home.ProjectId, moduleName);
            }

            return result is null ? null : [.. Convert(home.ProjectId, moduleName, source, result.Diagnostics)];
        }

        catch (Exception ex)
        {
            // A reseed can race this and change the generation; the next pause asks again.
            Log.Info($"live: {moduleName} could not be analysed ({ex.GetType().Name})");
            return null;
        }
    }

    /// <summary>
    /// Where the engine lives. Beside the shim in an installation; in the build tree during
    /// development, so a developer does not have to install to try a change.
    /// </summary>
    internal static string EnginePath()
    {
        var directory = ShimModule.SharedDirectory;

        if (directory is null)
        {
            return ProductIdentity.EngineFileName;
        }

        var installed = Path.Combine(directory, ProductIdentity.EngineFileName);

        if (File.Exists(installed))
        {
            return installed;
        }

        // In a build tree the engine sits in its own output folder, and how deep the shim's output
        // is below the repository root depends on configuration and target. Walking up to find it
        // is correct for every layout; counting directory separators is correct for exactly one.
        var probe = new DirectoryInfo(directory);

        for (var depth = 0; depth < 8 && probe is not null; depth++)
        {
            var candidate = Path.Combine(probe.FullName, "engine", "dist", ProductIdentity.EngineFileName);

            if (File.Exists(candidate))
            {
                return candidate;
            }

            probe = probe.Parent;
        }

        return installed;
    }

    public async ValueTask DisposeAsync()
    {
        await _stopping
            .CancelAsync()
            .ConfigureAwait(false);

        if (Interlocked.Exchange(ref _engine, null) is { } engine)
        {
            await engine
                .DisposeAsync()
                .ConfigureAwait(false);
        }

        _openProjects.Clear();
        _symbolWantedProjects.Clear();
        _projectMeta.Clear();
        _stopping.Dispose();
        _onePass.Dispose();
    }
}
