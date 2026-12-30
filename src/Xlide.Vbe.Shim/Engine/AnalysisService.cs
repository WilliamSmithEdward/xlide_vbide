using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Engine;

/// <summary>One finding, positioned the way the editing surface wants it.</summary>
/// <param name="Project">
/// Identity of the project the module belongs to, so a finding about Book1's Module1 never
/// decorates Book2's. Null only from paths that predate the qualification.
/// </param>
internal sealed record Finding(
    string Module,
    string? Code,
    string Message,
    string Severity,
    int StartLine,
    int StartColumn,
    int EndLine,
    int EndColumn,
    string? Project = null,
    /// <summary>
    /// `unnecessary` for code the module does not need, which the surface fades rather than
    /// underlines. The analyzer decides it per rule and the engine attaches it per finding, so
    /// nothing between here and the page has to know which rules those are.
    /// </summary>
    string? Tag = null
);

/// <summary>Lifecycle status of the background analysis engine process (#567).</summary>
internal enum AnalysisEngineState
{
    Starting,
    Ready,
    Restarting,
    Unavailable
}

/// <summary>
/// Keeps the engine supplied with the editor's current sources and hands back findings.
///
/// Everything asynchronous lives here rather than in the add-in's lifetime code, because the two
/// have opposite constraints: the add-in must never block the host thread, and the engine must
/// never be asked two things at once. This owns the boundary between them.
/// </summary>
internal sealed partial class AnalysisService : IAsyncDisposable
{
    private readonly DispatchObject _editor;
    private readonly CancellationTokenSource _stopping = new();
    private readonly CancellationToken _stoppingToken;
    private EngineClient? _engine;
    private int _generation;

    /// <summary>
    /// The developer's machine-wide rule severity overrides, riding every diagnostics request.
    ///
    /// A volatile swap of an immutable dictionary rather than a lock: the passes read it on
    /// their own threads, the session writes it when the settings change, and a pass that reads
    /// the old edition for one more module is indistinguishable from the settings having changed
    /// a moment later. The REANALYSIS the session provokes after a change is what makes the new
    /// edition land everywhere.
    /// </summary>
    private volatile IReadOnlyDictionary<string, string>? _severityOverrides;

    /// <summary>Projects excluded from analysis and Problems (#344).</summary>
    private volatile IReadOnlyList<string>? _ignoredProjects;

    /// <summary>Active display/analyzer locale ("en" by default, or one of ProductSettings.SupportedLanguages).</summary>
    private readonly object _localeGate = new();
    private volatile string _locale = "en";

    /// <summary>
    /// Adopts the developer's chosen locale across both engine lanes and re-runs analysis when changed.
    /// </summary>
    public void UseLocale(string? locale, bool reanalyse = true)
    {
        var normalized = ProductSettings.NormalizeLanguage(locale);
        var adopted = normalized is { Length: > 0 } ? normalized : "en";
        Task? switching = null;

        lock (_localeGate)
        {
            if (string.Equals(_locale, adopted, StringComparison.Ordinal))
            {
                return;
            }

            _locale = adopted;

            if (_engine is { IsRunning: true } engine)
            {
                // Reserved synchronously under _localeGate so both engine lanes enter their
                // CallKind.Barrier queues in strict FIFO call order before UseLocale returns.
                switching = engine.SetLocaleAsync(adopted, _stoppingToken);
            }

            else
            {
                Interlocked.Increment(ref _policyEdition);
            }
        }

        if (switching is not null)
        {
            _ = CompleteLocaleSwitchAsync(adopted, switching, reanalyse);
        }
    }

    private async Task CompleteLocaleSwitchAsync(string adopted, Task switching, bool reanalyse)
    {
        try
        {
            await switching.ConfigureAwait(false);
            Interlocked.Increment(ref _policyEdition);

            if (reanalyse && !_stoppingToken.IsCancellationRequested)
            {
                Reanalyse();
            }
        }

        catch (OperationCanceledException)
        {
            // Session shutting down.
        }

        catch (Exception ex)
        {
            Interlocked.Increment(ref _policyEdition);
            Log.Warn($"engine: locale switch to '{adopted}' failed ({ex.GetType().Name})");

            if (reanalyse && !_stoppingToken.IsCancellationRequested && _engine is { IsRunning: false })
            {
                Reanalyse();
            }
        }
    }

    /// <summary>Adopts the developer's ignored-project list for every analysis from here on.</summary>
    public void UseIgnoredProjects(IReadOnlyList<string>? ignoredProjects)
    {
        var adopted = ignoredProjects is { Count: > 0 } ? ignoredProjects.ToArray() : null;

        if (!ProductSettings.SameIgnoredProjects(_ignoredProjects, adopted))
        {
            _ignoredProjects = adopted;
            Interlocked.Increment(ref _policyEdition);
        }
    }

    private bool IsProjectIgnored(string? projectId, string? displayName = null, string? projectName = null) =>
        ProductSettings.IsProjectIgnored(_ignoredProjects, projectId, displayName, projectName);

    private bool IsKnownProjectIgnored(string? projectId)
    {
        if (string.IsNullOrEmpty(projectId))
        {
            return false;
        }

        _projectMeta.TryGetValue(projectId, out var meta);
        return IsProjectIgnored(projectId, meta.DisplayName, meta.ProjectName);
    }

    /// <summary>
    /// A number that moves when the override POLICY moves, folded into the unchanged-project
    /// skip. The skip compares sources, and an override changes no source: without this, turning
    /// a rule off answered in words, wrote the settings file, provoked a pass - and the pass
    /// served every project its old findings, computed under the old policy, because the text
    /// had not moved. Measured live: the pane held `option-explicit-missing` through the whole
    /// suite's patience after the override that silences it.
    /// </summary>
    private int _policyEdition;

    /// <summary>Adopts the developer's rule overrides for every analysis from here on.</summary>
    public void UseSeverityOverrides(IReadOnlyDictionary<string, string>? overrides)
    {
        var adopted = overrides is { Count: > 0 } ? overrides : null;
        var stood = _severityOverrides;

        var same = adopted is null && stood is null
            || adopted is not null
                && stood is not null
                && adopted.Count == stood.Count
                && adopted.All(
                    entry => stood.TryGetValue(entry.Key, out var held)
                        && string.Equals(held, entry.Value, StringComparison.Ordinal)
                );

        _severityOverrides = adopted;

        if (!same)
        {
            Interlocked.Increment(ref _policyEdition);
        }
    }

    /// <summary>
    /// What a project was last seeded into the engine with, and what came of it.
    ///
    /// The sources are held so a pass can tell whether a project needs re-seeding at all. Most
    /// passes are provoked by a write-back to ONE module, and re-seeding a project whose text has
    /// not moved costs the whole project's analysis to produce the findings it produced last time.
    ///
    /// The generation is held PER PROJECT rather than in one field. It used to be one, which was
    /// true only because every project was re-seeded on every pass and so they all carried the
    /// same number. Once a pass can leave a project alone, the numbers diverge, and a live
    /// analysis naming the wrong one is answered "send project/open first" and draws nothing.
    /// </summary>
    private sealed record SeededProject(
        int Generation,
        Dictionary<string, string> Seeds,
        IReadOnlyList<Finding> Findings,
        IReadOnlyList<string> Types,
        IReadOnlyList<string> Procedures,
        int PolicyEdition,
        /// <summary>
        /// The references the seed carried, flattened. Part of the sameness gate for the same
        /// reason the policy edition is: `Dim wd As Word.Application` is correct in a project
        /// that references Word and an error in one that does not, so findings computed under an
        /// older reference set are findings about a project that no longer exists, however
        /// unchanged the text is. Adding the reference is the fix for that error, and until this
        /// was in the gate the error stayed on screen until something else was typed.
        /// </summary>
        string References
    );

    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, SeededProject> _seeded = new(
        StringComparer.OrdinalIgnoreCase
    );

    /// <summary>
    /// Generation most recently accepted by the engine via <c>project/open</c>, updated as soon as
    /// the open succeeds (before the pass finishes diagnosing every module). Live diagnostics and
    /// semantic tokens read this so they never send a stale generation mid-pass.
    /// </summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, int> _seededGenerations = new(
        StringComparer.OrdinalIgnoreCase
    );
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, (
        string? DisplayName,
        string? ProjectName
    )> _projectMeta = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Which seeding each project's record came from, numbered across the session and never
    /// reused. A project that REFERENCES another one is judged against that one's number (#207):
    /// a Public function added to a library clears `Variable not defined` in the workbook that
    /// calls it, and nothing in the workbook's own text or references moved.
    /// </summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, long> _seedEditions = new(
        StringComparer.OrdinalIgnoreCase
    );
    private long _seedEdition;

    /// <summary>Monotonically increases whenever any project is re-seeded after its text or references change.</summary>
    public long SeedEdition => Volatile.Read(ref _seedEdition);

    /// <summary>
    /// Fired when a pass finds a project's text has MOVED, with the module snapshot it just
    /// read - the whole project's sources, already in hand for the engine. The test runner's
    /// auto-rediscovery rides this so it never reads a module of its own: text scans on this
    /// snapshot cost microseconds where a COM walk costs a project read. Invoked on the pass's
    /// worker thread; the observer owns any hop back to the host.
    /// </summary>
    public Action<string, IReadOnlyList<EngineModule>>? SnapshotObserved { get; set; }

    /// <summary>
    /// Fired once a pass with the identity of every project the editor now holds. A workbook
    /// opening or closing is not something the developer did inside this product, so nothing
    /// else notices it on its own; the pass already enumerates the projects, which makes this
    /// the one place that can say so at no cost. Invoked on the pass's worker thread; the
    /// observer owns any hop back to the host.
    /// </summary>
    public Action<IReadOnlyCollection<string>>? ProjectsObserved { get; set; }

    /// <summary>
    /// One pass at a time, with at most one more remembered.
    ///
    /// <see cref="Reanalyse"/> has ten callers and used to start a pass from each, unguarded, so a
    /// gesture that tripped two of them ran two full passes over the same text. That is twice the
    /// analyzer's work for one answer, and worse: each pass takes a new generation and re-seeds,
    /// so the two race, and a live analysis that read the generation between them is refused.
    /// Coalesced, because a pass that has not started yet has nothing to say that a later one
    /// will not say better.
    /// </summary>
    private readonly SemaphoreSlim _onePass = new(1, 1);
    private int _passWanted;

    /// <summary>Said once per engine outage, not once per keystroke.</summary>
    private int _reportedEngineDown;

    /// <summary>Whether the engine ever connected, so a slow start is not reported as a death.</summary>
    private bool _engineHasBeenUp;

    /// <summary>True once initial startup has settled (connected or failed), distinguishing cold start from failure.</summary>
    private int _initialStartSettled;

    /// <summary>True once at least one full project-read pass has completed.</summary>
    private int _hasCompletedPass;
    private int _abandonedInitialPasses;
    private int _engineState = (int)AnalysisEngineState.Starting;
    private volatile string? _lastStartFailureDetail;
    private volatile string? _lastPublishedFailureDetail;

    /// <summary>Current engine lifecycle status for surface status banners and Problems (#567).</summary>
    public AnalysisEngineState EngineState => (AnalysisEngineState)Volatile.Read(ref _engineState);

    /// <summary>Most recent startup failure summary when the engine could not start (#576).</summary>
    public string? LastStartFailureDetail => _lastStartFailureDetail;

    /// <summary>Whether at least one full analysis pass has read and processed the open projects.</summary>
    public bool HasCompletedPass => Volatile.Read(ref _hasCompletedPass) != 0;

    /// <summary>Raised whenever <see cref="EngineState"/> transitions.</summary>
    public Action<AnalysisEngineState>? EngineStateChanged { get; set; }

    private void SetEngineState(AnalysisEngineState next)
    {
        var previous = (AnalysisEngineState)Interlocked.Exchange(ref _engineState, (int)next);
        var publishedDetail = next == AnalysisEngineState.Unavailable ? _lastStartFailureDetail : null;
        var previousDetail = Interlocked.Exchange(ref _lastPublishedFailureDetail, publishedDetail);

        if (previous != next || !string.Equals(previousDetail, publishedDetail, StringComparison.Ordinal))
        {
            EngineStateChanged?.Invoke(next);
        }
    }

    /// <summary>
    /// Raised the first time analysis stops after previously running (with the last failure detail,
    /// when known). The session turns it into something the developer can see; this class has no
    /// surface of its own.
    /// </summary>
    public Action<string?>? EngineStopped { get; set; }

    /// <summary>
    /// Raised when initial engine startup fails (missing executable, antivirus block, or timeout)
    /// so the session can clear "Starting analysis..." and tell the developer instead of silently
    /// leaving Problems, CodeLens, and References empty (#567, #576).
    /// </summary>
    public Action<string?>? EngineStartFailed { get; set; }

    /// <summary>
    /// Raised when the engine finishes coming up. The session uses it to take away the notice it
    /// put there while the wait was on; nothing else should depend on it, because a session whose
    /// engine never starts never raises it.
    /// </summary>
    public Action? EngineReady { get; set; }

    /// <summary>Whether the engine is up, for a caller deciding what to tell the developer.</summary>
    public bool EngineIsUp => _engine is { IsRunning: true };

    /*
     * ONE ANALYSIS PER DOCUMENT VERSION, and where it is actually enforced.
     *
     * Two callers ask about the module being edited. The LIVE path asks on a pause in typing and
     * sends the caret, so a half-typed expression is not underlined yet; the PASS asks with no
     * caret. Both are about the same text, and the second used to re-derive what the first had
     * just derived: on the 64,802-line fixture an analysis is nearly four seconds.
     *
     * The rule lives in the ENGINE, not here: a request with no caret is served from an answer
     * computed WITH one, for the same text. The reverse is refused, because serving an
     * unsuppressed answer to the caret puts the error back under the cursor mid-expression.
     *
     * This works in the order the product actually runs in. Typing defers the full pass
     * (`_fullAnalysisDeferred`) and lets the live analysis keep the shown module honest; the pass
     * comes afterwards, when things go quiet, and finds the answer already there.
     *
     * It does NOT help a host rewrite - a write through the api, a format, a rename - which
     * skips the deferral on purpose, because the developer just watched the text change and the
     * Problems pane has to follow it now. Those pay for one analysis, which is the right answer:
     * there is nothing to reuse, because no live analysis ran.
     */

    /// <summary>
    /// Projects the engine has been seeded with. Concurrent because pool threads write it
    /// during a pass while feature calls read it, and the session's host thread now asks it
    /// whether a shown project is known at all.
    /// </summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, byte> _openProjects = new(
        StringComparer.OrdinalIgnoreCase
    );

    /// <summary>
    /// Projects whose modules were actively opened or navigated in the editor, so even an ignored
    /// project gets symbol-only seeding (navigation, references, CodeLens, hover, completion) while
    /// diagnostics, Problems, Tests, and Tags remain skipped (#567).
    /// </summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, byte> _symbolWantedProjects = new(
        StringComparer.OrdinalIgnoreCase
    );

    /// <summary>Marks a project as actively viewed so symbols stay available even if ignored (#567).</summary>
    public void NoteProjectWantedForSymbols(string? projectId)
    {
        if (!string.IsNullOrEmpty(projectId))
        {
            _symbolWantedProjects.TryAdd(projectId, 0);
        }
    }

    /// <summary>Drops on-demand symbol retention when an ignored project is not shown.</summary>
    public void ForgetSymbolWantedProject(string? projectId)
    {
        if (!string.IsNullOrEmpty(projectId))
        {
            _symbolWantedProjects.TryRemove(projectId, out _);
        }
    }

    /// <summary>Whether an ignored project has been intentionally opened for symbol queries only.</summary>
    private bool IsIgnoredWithoutSymbols(string? projectId) =>
        projectId is { Length: > 0 } && IsKnownProjectIgnored(projectId) && !_openProjects.ContainsKey(projectId);

    /// <summary>
    /// Which projects each module name belonged to at the last pass, and what kind of module
    /// each was. Requests arrive with a module name and nothing else; this is what turns the
    /// name back into the engine's addressing. A name can live in several open workbooks at
    /// once, so the value is every home it has, and resolution prefers the shown project.
    /// Swapped wholesale per pass - readers snapshot the reference.
    /// </summary>
    private Dictionary<string, List<(string ProjectId, string ModuleType)>> _moduleHomes = new(
        StringComparer.OrdinalIgnoreCase
    );

    /// <summary>
    /// Identity of the project whose module the surface is showing, kept by the session. The
    /// tie-break when a bare module name has homes in more than one workbook.
    /// </summary>
    public string? PreferredProject { get; set; }

    /// <summary>
    /// The engine address a bare module name means right now.
    ///
    /// Almost every request is about the module on the surface - live text, diagnostics,
    /// completion, hover, everything the editor itself asks - and for those the shown project
    /// always wins: its home when the name has one there, and the shown project directly when
    /// the pass has not seeded it yet, because answering with a same-named module elsewhere is
    /// exactly how one workbook's live text overwrote another's. Only the outline serves
    /// modules that are NOT on the surface (the tree's rows), and it says so: for those a
    /// name's own home stands even when another project is shown. Null when nothing can say.
    /// </summary>
    private (string ProjectId, string ModuleType)? ResolveHome(string moduleName, bool aboutShownModule = true)
    {
        var homes = _moduleHomes;
        var preferred = PreferredProject;
        var preferredBlocked = preferred is not null && IsIgnoredWithoutSymbols(preferred);

        if (aboutShownModule && preferredBlocked)
        {
            return null;
        }

        if (homes.TryGetValue(moduleName, out var candidates) && candidates.Count > 0)
        {
            if (preferred is not null)
            {
                foreach (var candidate in candidates)
                {
                    if (string.Equals(candidate.ProjectId, preferred, StringComparison.OrdinalIgnoreCase))
                    {
                        return preferredBlocked ? null : candidate;
                    }
                }
            }

            if (preferredBlocked && !_projectMeta.ContainsKey(preferred!))
            {
                return null;
            }

            if (!aboutShownModule || preferred is null)
            {
                foreach (var candidate in candidates)
                {
                    if (!IsIgnoredWithoutSymbols(candidate.ProjectId))
                    {
                        return candidate;
                    }
                }

                return null;
            }

            return (preferred, "standard");
        }

        if (preferredBlocked)
        {
            return null;
        }

        if (aboutShownModule && preferred is not null)
        {
            return (preferred, "standard");
        }

        // A module no pass has seen, with nothing shown: a single open project is still a safe
        // address for it. Enumerate directly rather than Count + First() to avoid a TOCTOU race.
        string? sole = null;

        foreach (var entry in _openProjects)
        {
            if (IsIgnoredWithoutSymbols(entry.Key))
            {
                continue;
            }

            if (sole is not null)
            {
                return null;
            }

            sole = entry.Key;
        }

        return sole is not null ? (sole, "standard") : null;
    }

    public AnalysisService(DispatchObject editor)
    {
        _editor = editor;
        _stoppingToken = _stopping.Token;
    }

    /// <summary>
    /// Runs an action on the host thread, which owns the object model, answering false while
    /// there is nothing to carry it. The full pass runs on pool threads - the pipe conversation
    /// belongs there - but the read of the projects does not: the editor's objects live on the
    /// host's thread, and calling them from anywhere else worked only by luck. Wired by the
    /// session to the overlay's action timer.
    /// </summary>
    public Func<Action, bool>? HostMarshal { get; set; }

    /// <summary>
    /// Optional host-thread overlay returning pending/deferred Break Mode surface text for
    /// <c>(moduleName, projectDisplay)</c> so full re-analysis passes never clobber unwritten
    /// break-mode edits in the analyzer engine (#607).
    /// </summary>
    public Func<string, string?, string?>? DeferredSourceOverlay { get; set; }

    /// <summary>Raised when a module has been analysed.</summary>
    public event Action<IReadOnlyList<Finding>>? FindingsReady;

    /// <summary>
    /// Raised after a pass has seeded every project, with the union of the projects' words:
    /// names that denote types and names that denote procedures, for the surface's tokenizer.
    /// </summary>
    public event Action<IReadOnlyList<string>, IReadOnlyList<string>>? LanguageFactsReady;

    /// <summary>True once an engine is running and answering.</summary>
    public bool IsReady => _engine is { IsRunning: true };

    /// <summary>The analyzer's rule catalog, or null while the engine is not up.</summary>
    public async Task<EngineAnalysisRules?> RulesAsync(CancellationToken cancellation)
    {
        var engine = _engine;

        if (engine is not { IsRunning: true })
        {
            return null;
        }

        try
        {
            return await engine
                .RulesAsync(cancellation)
                .ConfigureAwait(false);
        }

        catch (Exception ex)
        {
            Log.Info($"engine: the rule catalog could not be read ({ex.GetType().Name})");
            return null;
        }
    }

    /// <summary>
    /// The running engine, for callers that need to ask it something this service does not itself
    /// wrap. Null until it is up, which is what the import/export planner tests before choosing
    /// between the shared planner and the built-in one.
    /// </summary>
    public EngineClient? Engine => _engine is { IsRunning: true } running ? running : null;

    /// <summary>True when a pass has seeded this project into the engine.</summary>
    public bool KnowsProject(string projectId) => _openProjects.ContainsKey(projectId);

    /// <summary>
    /// Starts the engine and analyses everything currently open.
    ///
    /// Started rather than awaited: this is called while the host is still bringing itself up, and
    /// nothing here is worth delaying that for.
    /// </summary>
    public void Start() => Start(restarting: false);

    private void Start(bool restarting)
    {
        if (_stoppingToken.IsCancellationRequested)
        {
            if (restarting)
            {
                Volatile.Write(ref _engineRestarting, 0);
            }

            return;
        }

        SetEngineState(restarting ? AnalysisEngineState.Restarting : AnalysisEngineState.Starting);
        var enginePath = EnginePath();
        Log.Info($"engine: looking for {enginePath}");

        _ = Task.Run(
            async () =>
            {
                try
                {
                    EngineClient? started;
                    EngineStartFailure? startFailure = null;
                    Task? catchupLocale = null;
                    var catchupTarget = "en";

                    try
                    {
                        var startResult = await EngineClient
                            .StartWithDiagnosticsAsync(enginePath, _stoppingToken)
                            .ConfigureAwait(false);
                        started = startResult.Client;
                        startFailure = startResult.Failure;

                        if (started is not null)
                        {
                            _lastStartFailureDetail = null;
                            // Apply the configured locale BEFORE publishing `started` to `_engine`, so no
                            // concurrent caller on either lane can observe a newly started engine in English
                            // ahead of `workspace/setLocale`.
                            var prePublishLocale = _locale;

                            if (!string.Equals(prePublishLocale, "en", StringComparison.Ordinal))
                            {
                                try
                                {
                                    await started
                                        .SetLocaleAsync(prePublishLocale, _stoppingToken)
                                        .ConfigureAwait(false);
                                }

                                catch (Exception ex) when (ex is not OperationCanceledException)
                                {
                                    Log.Warn(
                                        $"engine: initial locale '{prePublishLocale}' could not be applied ({ex.GetType().Name})"
                                    );
                                }
                            }

                            EngineClient? previous;

                            lock (_localeGate)
                            {
                                previous = Interlocked.Exchange(ref _engine, started);

                                if (!string.Equals(_locale, prePublishLocale, StringComparison.Ordinal))
                                {
                                    catchupTarget = _locale;
                                    catchupLocale = started.SetLocaleAsync(catchupTarget, _stoppingToken);
                                }
                            }

                            if (previous is not null && !ReferenceEquals(previous, started))
                            {
                                await previous
                                    .DisposeAsync()
                                    .ConfigureAwait(false);
                            }

                            // Re-check after publishing _engine so a concurrent DisposeAsync that ran
                            // before the exchange cannot miss this instance and leak the child process.
                            if (_stoppingToken.IsCancellationRequested)
                            {
                                if (ReferenceEquals(Interlocked.CompareExchange(ref _engine, null, started), started))
                                {
                                    await started
                                        .DisposeAsync()
                                        .ConfigureAwait(false);
                                }

                                return;
                            }
                        }
                    }

                    finally
                    {
                        Volatile.Write(ref _initialStartSettled, 1);

                        // Open for the next death only once this start has settled, whichever way,
                        // so a pass asked for while it was coming up cannot start a second engine,
                        // and a start that threw does not leave every later pass waiting on it.
                        if (restarting)
                        {
                            Volatile.Write(ref _engineRestarting, 0);
                        }
                    }

                    if (started is null)
                    {
                        if (_stoppingToken.IsCancellationRequested)
                        {
                            return;
                        }

                        _lastStartFailureDetail = startFailure?.Detail;
                        Volatile.Write(ref _lastStartFailureAt, Environment.TickCount64);
                        SetEngineState(AnalysisEngineState.Unavailable);

                        if (_engineHasBeenUp)
                        {
                            NotifyEngineStopped();
                        }

                        else
                        {
                            NotifyEngineStartFailed();
                        }

                        return;
                    }

                    if (catchupLocale is not null)
                    {
                        try
                        {
                            await catchupLocale.ConfigureAwait(false);
                            Interlocked.Increment(ref _policyEdition);
                        }

                        catch (Exception ex) when (ex is not OperationCanceledException)
                        {
                            Log.Warn(
                                $"engine: catch-up locale '{catchupTarget}' could not be applied ({ex.GetType().Name})"
                            );
                        }
                    }

                    // Remembered so that "analysis has stopped" is only ever said about analysis that
                    // was running. The engine starts asynchronously, and a pass asked for in the
                    // second before it connects takes the same early return as a pass asked for after
                    // it has died - which would greet a developer with "analysis has stopped" as the
                    // editor opened.
                    _engineHasBeenUp = true;
                    Volatile.Write(ref _reportedEngineDown, 0);
                    Volatile.Write(ref _engineStartedAt, Environment.TickCount64);
                    SetEngineState(AnalysisEngineState.Ready);

                    EngineReady?.Invoke();

                    // Watch for idle process death now that _engineRestarting has settled and
                    // _engineHasBeenUp is recorded, then immediately verify the process did not exit
                    // in the gap between connecting and attaching the watcher (#576).
                    started.UnexpectedExit = detail => OnEngineUnexpectedExit(started, detail);

                    if (!started.IsRunning)
                    {
                        OnEngineUnexpectedExit(started, started.LastFailureDetail);
                        return;
                    }

                    // Through the gate, but NOT through Reanalyse: that returns early unless the
                    // client already reports itself running, and the first pass is the one pass
                    // nothing else will provoke if it is skipped. The editor would sit unsquiggled
                    // until the developer happened to write a module.
                    Interlocked.Exchange(ref _passWanted, 1);
                    await RunPassesAsync().ConfigureAwait(false);
                }

                catch (OperationCanceledException)
                {
                    // The session ended while the engine was starting.
                }

                catch (Exception ex)
                {
                    Log.Error("engine: start-up failed", ex);
                    _lastStartFailureDetail = EngineStartFailure.FromException(ex).Detail;
                    Volatile.Write(ref _lastStartFailureAt, Environment.TickCount64);
                    SetEngineState(AnalysisEngineState.Unavailable);

                    if (_engineHasBeenUp)
                    {
                        NotifyEngineStopped();
                    }

                    else
                    {
                        NotifyEngineStartFailed();
                    }
                }
            }
        );
    }

    /// <summary>
    /// Forces a fresh analysis pass over every open project (and restarts the engine if it failed
    /// to start or stopped earlier in the session), backing the Problems panel's Refresh / Retry
    /// button (#567).
    /// </summary>
    public void ForceReanalyse()
    {
        if (_stoppingToken.IsCancellationRequested)
        {
            return;
        }

        Interlocked.Increment(ref _policyEdition);

        if (_engine is not { IsRunning: true })
        {
            if (Volatile.Read(ref _engineRestarting) == 1 || Volatile.Read(ref _initialStartSettled) == 0)
            {
                return;
            }

            if (Interlocked.CompareExchange(ref _engineRestarting, 1, 0) != 0)
            {
                return;
            }

            Volatile.Write(ref _engineRestarts, 0);
            Volatile.Write(ref _reportedEngineDown, 0);
            Volatile.Write(ref _initialAutoRetries, 0);
            Volatile.Write(ref _abandonedInitialPasses, 0);

            var dead = Interlocked.Exchange(ref _engine, null);
            _seeded.Clear();
            _seededGenerations.Clear();
            _openProjects.Clear();
            _colouring.Clear();
            _liveVersions.Clear();
            SetEngineState(AnalysisEngineState.Restarting);

            if (_engineHasBeenUp)
            {
                EngineRestarting?.Invoke();
            }

            _ = Task.Run(async () =>
            {
                try
                {
                    if (dead is not null)
                    {
                        await dead
                            .DisposeAsync()
                            .ConfigureAwait(false);
                    }
                }

                catch (Exception ex)
                {
                    Log.Info($"engine: the dead engine did not dispose cleanly ({ex.GetType().Name})");
                }

                if (_stoppingToken.IsCancellationRequested)
                {
                    Volatile.Write(ref _engineRestarting, 0);
                    return;
                }

                Start(restarting: true);
            });
            return;
        }

        Interlocked.Exchange(ref _passWanted, 1);
        _ = Task.Run(RunPassesAsync);
    }

    /// <summary>
    /// Reads every project from the editor and analyses each module.
    ///
    /// Reading crosses into the host, so it happens on the caller's thread and produces plain data;
    /// everything after that is off it. Mixing the two is what turns an analysis pass into a stall.
    /// </summary>
    /// <summary>
    /// Re-runs analysis over everything the editor currently holds.
    ///
    /// Started rather than awaited, and called from the host thread after a module has been
    /// written. Reading the projects has to happen on that thread because the object model is
    /// apartment bound, but the engine round trip must not block it, so the read happens first and
    /// the waiting happens elsewhere.
    /// </summary>
    public void Reanalyse()
    {
        if (_engine is not { IsRunning: true })
        {
            // Initial start is still in flight; its completion will run the first pass.
            if (Volatile.Read(ref _initialStartSettled) == 0)
            {
                return;
            }

            // Started again first, a bounded number of times (see TryRestartEngine). The first
            // pass of the new engine is the pass this call was asking for.
            if (TryRestartEngine())
            {
                return;
            }

            // Said out loud. This is the path a session takes for the rest of its life once the
            // engine has died and its restarts are spent, and it used to take it in silence, so
            // the symptom was squiggles that stopped following the code with nothing anywhere
            // saying why (2026-08-08, found by killing the engine process on purpose).
            Log.Warn("engine: a pass was asked for, but the engine is not running; nothing was analysed");

            // AND SAID ON SCREEN, once.
            //
            // The log line above has been here since the day this was found, and a log is not
            // where a developer looks. What they see is the Problems panel reading "0 Errors",
            // which is exactly what it reads when the code is genuinely clean - so the one state
            // in which the panel means nothing is indistinguishable from the state in which it
            // means everything is fine (2026-08-09).
            //
            // Raised HERE rather than from a timer because this is the honest moment: something
            // just changed and nothing analysed it. An idle editor stops polling altogether, so a
            // timer would not have fired at all.
            if (_engineHasBeenUp)
            {
                _lastStartFailureDetail ??= _engine?.LastFailureDetail;
                SetEngineState(AnalysisEngineState.Unavailable);
                NotifyEngineStopped();
            }

            else
            {
                _lastStartFailureDetail ??= _engine?.LastFailureDetail;
                SetEngineState(AnalysisEngineState.Unavailable);
                NotifyEngineStartFailed();
            }

            return;
        }

        // Asked for BEFORE trying to run, so a request that arrives while a pass is in flight is
        // never lost: whoever holds the gate re-reads this before letting go.
        Interlocked.Exchange(ref _passWanted, 1);
        _ = Task.Run(RunPassesAsync);
    }

    /// <summary>
    /// Returns the running engine for an interactive language-feature query, or null when it is
    /// unavailable. If the engine was previously running and died while idle, triggers immediate
    /// status transition and bounded auto-restart so References and Definitions never silently
    /// pretend no matches exist (#576).
    /// </summary>
    private EngineClient? RequireRunningEngine()
    {
        var engine = _engine;

        if (engine is { IsRunning: true })
        {
            return engine;
        }

        if (engine is not null && _engineHasBeenUp && !_stoppingToken.IsCancellationRequested)
        {
            OnEngineUnexpectedExit(engine, engine.LastFailureDetail);
        }

        return null;
    }

    private void OnEngineUnexpectedExit(EngineClient exited, string? detail)
    {
        if (_stoppingToken.IsCancellationRequested || !ReferenceEquals(_engine, exited))
        {
            return;
        }

        var resolvedDetail = detail is { Length: > 0 } ? detail : exited.LastFailureDetail;

        if (resolvedDetail is { Length: > 0 })
        {
            _lastStartFailureDetail = resolvedDetail;
        }

        Log.Warn(
            $"engine: process exited unexpectedly{(resolvedDetail is { Length: > 0 } ? $" ({resolvedDetail})" : string.Empty)}"
        );

        if (TryRestartEngine())
        {
            return;
        }

        if (!_stoppingToken.IsCancellationRequested)
        {
            SetEngineState(AnalysisEngineState.Unavailable);
            NotifyEngineStopped();
        }
    }

    /// <summary>How many times one session starts an engine that has died.</summary>
    private const int MostEngineRestarts = 3;

    /// <summary>How long an engine runs before its death stops counting against the limit.</summary>
    private const long HealthyEngineLifeMs = 10 * 60 * 1000;

    /// <summary>Cooldown before automatically retrying once after a failed cold start (#567).</summary>
    private const long InitialRetryCooldownMs = 15_000;
    private int _engineRestarts;
    private int _engineRestarting;
    private int _initialAutoRetries;
    private long _engineStartedAt;
    private long _lastStartFailureAt;

    /// <summary>Raised when a dead engine is being started again, so the surface can say so.</summary>
    public Action? EngineRestarting { get; set; }

    /// <summary>
    /// Starts the engine again after it has died, and answers whether it did (or already is).
    ///
    /// An engine that died used to stay dead for the session: "Analysis has stopped ... close and
    /// reopen the editor" (#257, where a large database ran it out of memory). It is a separate
    /// process holding nothing that cannot be sent again, so it is started again, and everything
    /// this service believes the old one knew is forgotten first: the seeds, so every project is
    /// seeded into the new one, and the open set, so nothing is asked about a project it has not
    /// been told of. Live text follows through LiveMirrorMissing, as it does for any engine that
    /// has no mirror of a module.
    ///
    /// BOUNDED, because whatever killed it may kill the next one: a project that runs the engine
    /// out of memory would otherwise start one a pass for ever. After the last restart the
    /// session says analysis has stopped, as before.
    /// </summary>
    private bool TryRestartEngine()
    {
        if (_stoppingToken.IsCancellationRequested)
        {
            return false;
        }

        if (Volatile.Read(ref _engineRestarting) == 1)
        {
            // One is already coming up; its first pass covers this request.
            return true;
        }

        if (!_engineHasBeenUp)
        {
            // Allow one automatic retry after a cold-start failure (for example, antivirus scanning
            // the binary on first run) once the cooldown has elapsed (#567).
            if (
                Volatile.Read(ref _initialStartSettled) == 0
                || Volatile.Read(ref _initialAutoRetries) >= 1
                || Environment.TickCount64 - Volatile.Read(ref _lastStartFailureAt) < InitialRetryCooldownMs
                || Interlocked.CompareExchange(ref _engineRestarting, 1, 0) != 0
            )
            {
                return Volatile.Read(ref _engineRestarting) == 1;
            }

            Interlocked.Increment(ref _initialAutoRetries);
            Log.Warn("engine: initial start did not connect; retrying once");
            Start(restarting: true);
            return true;
        }

        // An engine that ran for a good while before dying did not die of what it was started
        // with, so its death does not count against the ones before it: a long session over a
        // large project may lose one every few hours and should get it back each time.
        var healthyRun = Environment.TickCount64 - Volatile.Read(ref _engineStartedAt) > HealthyEngineLifeMs;

        if (
            (!healthyRun && Volatile.Read(ref _engineRestarts) >= MostEngineRestarts)
            || Interlocked.CompareExchange(ref _engineRestarting, 1, 0) != 0
        )
        {
            return Volatile.Read(ref _engineRestarting) == 1;
        }

        if (healthyRun)
        {
            Volatile.Write(ref _engineRestarts, 0);
            Volatile.Write(ref _engineStartedAt, Environment.TickCount64);
        }

        var attempt = Interlocked.Increment(ref _engineRestarts);
        Log.Warn($"engine: not running; starting it again (restart {attempt} of {MostEngineRestarts})");

        var dead = Interlocked.Exchange(ref _engine, null);
        _seeded.Clear();
        _seededGenerations.Clear();
        _openProjects.Clear();
        _colouring.Clear();
        _liveVersions.Clear();
        SetEngineState(AnalysisEngineState.Restarting);
        EngineRestarting?.Invoke();

        _ = Task.Run(async () =>
        {
            try
            {
                if (dead is not null)
                {
                    await dead
                        .DisposeAsync()
                        .ConfigureAwait(false);
                }
            }

            catch (Exception ex)
            {
                Log.Info($"engine: the dead engine did not dispose cleanly ({ex.GetType().Name})");
            }

            if (_stoppingToken.IsCancellationRequested)
            {
                Volatile.Write(ref _engineRestarting, 0);
                return;
            }

            Start(restarting: true);
        });
        return true;
    }

    /// <summary>
    /// Runs passes until nothing more is wanted, one at a time.
    ///
    /// A caller who finds the gate held returns immediately rather than queueing: the pass in
    /// flight will see the flag and run again, and two passes over the same text differ only in
    /// how long the developer waits.
    /// </summary>
    private async Task RunPassesAsync()
    {
        if (_stoppingToken.IsCancellationRequested)
        {
            return;
        }

        bool entered;

        try
        {
            entered = await _onePass
                .WaitAsync(0, CancellationToken.None)
                .ConfigureAwait(false);
        }

        catch (ObjectDisposedException)
        {
            return;
        }

        if (!entered)
        {
            return;
        }

        try
        {
            while (Interlocked.Exchange(ref _passWanted, 0) == 1)
            {
                try
                {
                    await AnalyseEverythingAsync().ConfigureAwait(false);
                }

                catch (OperationCanceledException)
                {
                    // Shutting down or a pipe call timed out. Say which, and when we are NOT
                    // shutting down fall through so a wedged engine whose IsRunning flipped false
                    // gets restarted right here instead of staying silent until the next edit.
                    Log.Warn(
                        "engine: a pass was abandoned before it published; "
                            + (_stoppingToken.IsCancellationRequested
                                ? "the session is shutting down"
                                : "a call it was waiting on gave up")
                    );

                    if (_stoppingToken.IsCancellationRequested)
                    {
                        return;
                    }
                }

                catch (Exception ex)
                {
                    // Per pass, so one failure does not swallow the pass queued behind it.
                    Log.Error("engine: re-analysis failed", ex);
                }

                // A pass is where an engine usually dies (#257: out of memory part-way through
                // one), and the developer may not write anything for a while afterwards. So the
                // death is acted on here, as it is found, rather than at their next edit. The new
                // engine's own start runs the pass this one could not finish.
                if (_engineHasBeenUp && _engine is { IsRunning: false })
                {
                    if (!TryRestartEngine())
                    {
                        _lastStartFailureDetail ??= _engine?.LastFailureDetail;
                        SetEngineState(AnalysisEngineState.Unavailable);
                        NotifyEngineStopped();
                    }

                    break;
                }
            }
        }

        finally
        {
            try
            {
                _onePass.Release();
            }

            catch (ObjectDisposedException) { }
        }

        // The gap between the last read of the flag and the release above is the one place a
        // request can be dropped: it sets the flag, finds the gate still held, and leaves. Read
        // once more now that the gate is open, and start over if that is what happened.
        if (!_stoppingToken.IsCancellationRequested && Volatile.Read(ref _passWanted) == 1)
        {
            _ = Task.Run(RunPassesAsync);
        }
    }

    private void NotifyEngineStopped()
    {
        if (_engineHasBeenUp && Interlocked.Exchange(ref _reportedEngineDown, 1) == 0)
        {
            EngineStopped?.Invoke(_lastStartFailureDetail);
        }
    }

    private void NotifyEngineStartFailed()
    {
        if (Interlocked.Exchange(ref _reportedEngineDown, 1) == 0)
        {
            EngineStartFailed?.Invoke(_lastStartFailureDetail);
        }
    }

    /// <summary>
    /// Streams a module's live text to the engine, whole or as edits. Fire-and-forget, but its
    /// place in the pipe's order is registered before this returns, so a request made a moment
    /// later is always about text the engine already holds. A caller who knows the module's
    /// project says so; the rest resolve by name, shown project first.
    /// </summary>
    public void NotifyLiveText(
        string moduleName,
        string? source,
        EngineTextEdit[]? edits,
        string? projectId = null,
        int? length = null
    )
    {
        if (_engine is not { IsRunning: true } engine)
        {
            return;
        }

        if (projectId is { Length: > 0 } && IsIgnoredWithoutSymbols(projectId))
        {
            return;
        }

        var home = projectId is { Length: > 0 }
            ? projectId
            : ResolveHome(moduleName) is { } found ? found.ProjectId : null;

        if (home is null || IsIgnoredWithoutSymbols(home))
        {
            return;
        }

        // Anything that changes what the engine holds for this module moves its version, which
        // is half of what the colouring cache below is keyed on.
        _liveVersions.AddOrUpdate(TokenKey(home, moduleName), 1, (_, was) => was + 1);

        engine.NotifyDidChange(home, moduleName, source, edits, length);
    }

    /// <summary>How many times a module's live text has been streamed to the engine.</summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<(
        string Project,
        string Module
    ), long> _liveVersions = new();

    /// <summary>
    /// The colouring last handed out for a module, with the two numbers that make it still true:
    /// the generation its project was seeded at, and how many live edits the engine has been
    /// told about since. Either one moving is a different answer; neither moving cannot be.
    /// </summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<(string Project, string Module), (
        int Generation,
        long LiveVersion,
        EngineSemanticToken[] Tokens
    )> _colouring = new();

    /// <summary>A module, addressed by its project and its name, both folded: VBA does not
    /// tell two spellings of one name apart, and neither may this.</summary>
    private static (string Project, string Module) TokenKey(string projectId, string moduleName) =>
        (projectId.ToLowerInvariant(), moduleName.ToLowerInvariant());

    private void PruneModuleCaches(string projectId, HashSet<string>? keepModulesLower = null)
    {
        var projectKey = projectId.ToLowerInvariant();

        foreach (var key in _colouring.Keys)
        {
            if (
                string.Equals(key.Project, projectKey, StringComparison.Ordinal)
                && (keepModulesLower is null || !keepModulesLower.Contains(key.Module))
            )
            {
                _colouring.TryRemove(key, out _);
            }
        }

        foreach (var key in _liveVersions.Keys)
        {
            if (
                string.Equals(key.Project, projectKey, StringComparison.Ordinal)
                && (keepModulesLower is null || !keepModulesLower.Contains(key.Module))
            )
            {
                _liveVersions.TryRemove(key, out _);
            }
        }
    }

    /// <summary>
    /// The engine's own copy of a module, for comparing against the surface's. Null when there
    /// is no engine or no address for the module.
    /// </summary>
}
