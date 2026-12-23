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

/// <summary>
/// Keeps the engine supplied with the editor's current sources and hands back findings.
///
/// Everything asynchronous lives here rather than in the add-in's lifetime code, because the two
/// have opposite constraints: the add-in must never block the host thread, and the engine must
/// never be asked two things at once. This owns the boundary between them.
/// </summary>
internal sealed class AnalysisService : IAsyncDisposable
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

    /// <summary>
    /// Raised the first time a pass is wanted and the engine cannot serve it. The session turns it
    /// into something the developer can see; this class has no surface of its own.
    /// </summary>
    public Action? EngineStopped { get; set; }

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
    /// Which projects each module name belonged to at the last pass, and what kind of module
    /// each was. Requests arrive with a module name and nothing else; this is what turns the
    /// name back into the engine's addressing. A name can live in several open workbooks at
    /// once, so the value is every home it has, and resolution prefers the shown project.
    /// Swapped wholesale per pass - readers snapshot the reference.
    /// </summary>
    private Dictionary<string, List<(string ProjectId, string ModuleType)>> _moduleHomes =
    [
        with(StringComparer.OrdinalIgnoreCase)
    ];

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
        var preferredIgnored = preferred is not null && IsKnownProjectIgnored(preferred);

        if (aboutShownModule && preferredIgnored)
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
                        return preferredIgnored ? null : candidate;
                    }
                }
            }

            if (preferredIgnored && !_projectMeta.ContainsKey(preferred!))
            {
                return null;
            }

            if (!aboutShownModule || preferred is null)
            {
                foreach (var candidate in candidates)
                {
                    if (!IsKnownProjectIgnored(candidate.ProjectId))
                    {
                        return candidate;
                    }
                }

                return null;
            }

            return (preferred, "standard");
        }

        if (preferredIgnored)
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
            if (IsKnownProjectIgnored(entry.Key))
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

        var enginePath = EnginePath();
        Log.Info($"engine: looking for {enginePath}");

        _ = Task.Run(
            async () =>
            {
                try
                {
                    EngineClient? started;
                    Task? catchupLocale = null;
                    var catchupTarget = "en";

                    try
                    {
                        started = await EngineClient
                            .StartAsync(enginePath, _stoppingToken)
                            .ConfigureAwait(false);

                        if (started is not null)
                        {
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
                        if (restarting)
                        {
                            NotifyEngineStopped();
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

                    EngineReady?.Invoke();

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

                    if (restarting)
                    {
                        NotifyEngineStopped();
                    }
                }
            }
        );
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
            NotifyEngineStopped();

            return;
        }

        // Asked for BEFORE trying to run, so a request that arrives while a pass is in flight is
        // never lost: whoever holds the gate re-reads this before letting go.
        Interlocked.Exchange(ref _passWanted, 1);
        _ = Task.Run(RunPassesAsync);
    }

    /// <summary>How many times one session starts an engine that has died.</summary>
    private const int MostEngineRestarts = 3;

    /// <summary>How long an engine runs before its death stops counting against the limit.</summary>
    private const long HealthyEngineLifeMs = 10 * 60 * 1000;
    private int _engineRestarts;
    private int _engineRestarting;
    private long _engineStartedAt;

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
        if (!_engineHasBeenUp || _stoppingToken.IsCancellationRequested)
        {
            return false;
        }

        if (Volatile.Read(ref _engineRestarting) == 1)
        {
            // One is already coming up; its first pass covers this request.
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
            EngineStopped?.Invoke();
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

        if (projectId is { Length: > 0 } && IsKnownProjectIgnored(projectId))
        {
            return;
        }

        var home = projectId is { Length: > 0 }
            ? projectId
            : ResolveHome(moduleName) is { } found ? found.ProjectId : null;

        if (home is null || IsKnownProjectIgnored(home))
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        string? projectId = null
    )
    {
        if (_engine is not { IsRunning: true } engine)
        {
            return [];
        }

        var resolved = projectId is not null ? ResolveNamedHome(moduleName, projectId) : ResolveHome(moduleName);

        if (resolved is not { } home)
        {
            return [];
        }

        var result = await engine
            .CodeActionsAsync(home.ProjectId, moduleName, home.ModuleType, null, start, end, cancellation)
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
        if (_engine is not { IsRunning: true } engine)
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
        CancellationToken cancellation
    )
    {
        if (_engine is not { IsRunning: true } engine)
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
                cancellation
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
        CancellationToken cancellation
    )
    {
        if (_engine is not { IsRunning: true } engine)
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
                cancellation
            )
            .ConfigureAwait(false);

        return result?.Locations ?? [];
    }

    /// <summary>
    /// How many places in the workbook use the symbol at an offset of a named module, its
    /// declaration aside. Null when there is no engine, no address for the module, or no answer,
    /// which is a different fact from a symbol nothing uses.
    /// </summary>
    public async Task<int?> CountReferencesAsync(
        string moduleName,
        string? projectId,
        int offset,
        CancellationToken cancellation
    )
    {
        if (_engine is not { IsRunning: true } engine)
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
                waiting: false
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        if (_engine is not { IsRunning: true } engine)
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
        CancellationToken cancellation
    )
    {
        if (_engine is not { IsRunning: true } engine)
        {
            return null;
        }

        if (projectId is { Length: > 0 } && IsKnownProjectIgnored(projectId))
        {
            return null;
        }

        if (ResolveNamedHome(moduleName, projectId) is { } resolved)
        {
            return await engine
                .OutlineAsync(resolved.ProjectId, moduleName, resolved.ModuleType, source, cancellation)
                .ConfigureAwait(false);
        }

        if (source is not null && !IsKnownProjectIgnored(PreferredProject))
        {
            return await engine
                .OutlineAsync(projectId ?? "__unseeded__", moduleName, "standard", source, cancellation)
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
        if (_engine is not { IsRunning: true } engine)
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

        if (IsKnownProjectIgnored(projectId))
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
        if (_engine is not { IsRunning: true } engine)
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
                clock.Stop();
                long chars = 0;
                var components = 0;

                foreach (var snapshot in snapshots)
                {
                    components += snapshot.Modules.Length;

                    foreach (var module in snapshot.Modules)
                    {
                        chars += module.Source.Length;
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
        // between accept and tick, and a pass that waits forever would sit on nothing.
        try
        {
            return await read.Task
                .WaitAsync(TimeSpan.FromSeconds(10), _stoppingToken)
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

            if (ignored && !referencedByActive.Contains(snapshot.ProjectId))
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
                    Log.Info(
                        $"engine: {snapshot.ProjectId} opened for cross-project symbols (ignored; diagnostics skipped)"
                    );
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
                RemoveModuleHomes(tracked);
            }
        }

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
        if (_engine is not { IsRunning: true } engine)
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
        _projectMeta.Clear();
        _stopping.Dispose();
        _onePass.Dispose();
    }
}
