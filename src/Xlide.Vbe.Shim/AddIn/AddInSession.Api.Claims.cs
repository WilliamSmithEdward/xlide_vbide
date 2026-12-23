using System.Runtime.InteropServices;
using System.Text.Json;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Sync;

namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// The xlide api: the session's side of the local HTTP door.
///
/// SPLIT OFF AS A PARTIAL RATHER THAN REWRITTEN. Nothing here changed in the move. It lived in
/// AddInSession.cs, where two of its methods - the route switch and the on-host route switch - ran
/// to 1,407 and 1,019 lines and were, between them, 22% of a 10,784-line file that was itself 21%
/// of the product. The third longest member in that file is 223 lines, so the bulk was not spread
/// out: it was here, and it is one concern.
///
/// It WAS all inside `#if DEBUG`, which is what made the split so clean: the region was already
/// contiguous. The gate is a RUNTIME one now (the owner, 2026-08-22: "let's just have one api...
/// but we just include what we call xlide api in the production build... but it's off by default
/// in production, so we're not duplicating code"). A shipped build carries every route here and
/// listens on none of them until someone turns the door on from the agent card.
/// </summary>
internal sealed partial class AddInSession
{
    private void ClearDialogsWeRaised()
    {
        HashSet<string> ours;
        HashSet<string> kept;

        lock (_dialogGate)
        {
            if (_dialogsWeRaised.Count == 0 && _dialogsToKeep.Count == 0 && !_guardEverything)
            {
                return;
            }

            ours = new HashSet<string>(_dialogsWeRaised, StringComparer.Ordinal);
            kept = new HashSet<string>(_dialogsToKeep, StringComparer.Ordinal);
        }

        if (ours.Count > 0 || _guardEverything)
        {
            foreach (var dialog in DialogWatch.Dialogs())
            {
                // The locked-project row opens this prompt from the page, not from an API call.
                // A concurrent diagnostic request can overlap its arrival and falsely claim it.
                if (_nativeExplorerUnlockProject is not null && dialog.Caption == _nativeUnlockPromptCaption)
                {
                    continue;
                }

                if (kept.Contains(dialog.Window))
                {
                    continue;
                }

                var mine = ours.Contains(dialog.Window);

                // A dialog this door did not raise is cleared only while a caller has asked for the
                // guard, and only when it is a NOTICE. Declining a question nobody asked this door to
                // raise would be answering for the developer; clearing a notice only takes an already
                // finished announcement off the screen (and off the host thread it is holding).
                if (!mine && !(_guardEverything && DialogWatch.IsNotice(dialog)))
                {
                    continue;
                }

                lock (_dialogGate)
                {
                    if (_dialogsToKeep.Contains(dialog.Window))
                    {
                        continue;
                    }
                }

                var answer = DialogWatch.SafeAnswerFor(dialog);
                var pressed = answer is not null && DialogWatch.DismissWindow(dialog.Window, answer) ? answer : null;

                Log.Info(
                    pressed is null
                        ? $"xlide api: \"{dialog.Caption}\" has the editor and offers no safe button; leaving it"
                        : $"xlide api: cleared {(mine ? "our" : "a standing")} dialog \"{dialog.Caption}\""
                            + $"{(dialog.Text.Length > 0 ? $" ({dialog.Text})" : string.Empty)} with {pressed}, "
                            + $"host thread quiet for {PerfCounters.HeartbeatAgeMs}ms"
                );

                lock (_dialogGate)
                {
                    // UNDER THE GATE, like every read of it. This add was outside any lock while the
                    // `guard` route enumerated the same list from a request thread, which is a list
                    // being written during someone else's enumeration: rare, and an exception in a
                    // watcher rather than a wrong answer. It matters more now that `dialogs` reads it
                    // too, so there are two readers and one writer instead of one of each.
                    //
                    // OUR OWN SWEEPS LAND HERE TOO. They used to be left out (`!mine`), so a dialog
                    // this door raised and healed left no trace anywhere a caller could read:
                    // `recentlyCleared` answered empty, and "raised and swept" was indistinguishable
                    // from "never raised" (the exact ambiguity the field exists to resolve, and the
                    // same confusion that once had a suite read an empty list as a failure to raise
                    // on 2026-08-08). Measured 2026-08-28: a bare References raise, swept on the next
                    // request, with recentlyCleared answering [] throughout. The compile-error
                    // detection below had already paid for the gap once and routes around it.
                    if (pressed is not null)
                    {
                        _guardCleared.Add(
                            $"{dialog.Caption}: {dialog.Text}"
                                .Trim()
                                .TrimEnd(':')
                        );

                        if (_guardCleared.Count > 100)
                        {
                            _guardCleared.RemoveRange(0, _guardCleared.Count - 100);
                        }
                    }

                    _dialogsWeRaised.Remove(dialog.Window);
                }
            }
        }

        // Anything that closed on its own stops being this door's business.
        var alive = DialogWatch
            .Dialogs()
            .Select(row => row.Window)
            .ToHashSet(StringComparer.Ordinal);

        lock (_dialogGate)
        {
            _dialogsWeRaised.RemoveWhere(window => !alive.Contains(window));
            _dialogsToKeep.RemoveWhere(window => !alive.Contains(window));
        }
    }

    /// <summary>
    /// Dialogs a caller asked to keep. A request that means to open one - Call Stack is the
    /// standing example - passes keep=1, and what it raises is exempted from the sweep for
    /// as long as it stands. Without this the guard would helpfully cancel the very dialog
    /// the request existed to open.
    /// </summary>
    private readonly HashSet<string> _dialogsToKeep = [with(StringComparer.Ordinal)];

    /// <summary>
    /// When a request last asked to keep what it opens, by the tick count.
    ///
    /// Every request leaves a watch running for a few seconds after it answers, and each watch
    /// owns whatever appears in its window. A request that opens a dialog on purpose lands
    /// inside the watch of the request before it, and that watch looked first: it claimed the
    /// dialog as raised, and the next sweep cancelled a References dialog opened with keep=1
    /// before the keeping request's own watch had looked once (a hosted runner, 2026-12-04; the
    /// log has the claim on one thread and the sweep on another 1.3 seconds later). While a keep
    /// is this recent, a watch that was not asked to keep claims nothing.
    /// </summary>
    private long _keepAskedAt = -KeepClaimWindowMs;

    /// <summary>Longer than a watch runs, so every watch standing when a keep is asked is covered.</summary>
    private const long KeepClaimWindowMs = 4000;

    /// <summary>
    /// Whether to clear a NOTICE this door did not raise. Off unless a caller asks.
    ///
    /// The rule that a dialog the developer opened is theirs is right for a person at the
    /// keyboard and wrong for a harness: a compile error raised by an experiment stood for six
    /// minutes with the host thread behind it, and nothing in the session could say so because
    /// every other route answers normally while a modal pumps messages (2026-08-07). A harness
    /// turns this on for its run; nothing turns it on by itself.
    /// </summary>
    private volatile bool _guardEverything;

    /// <summary>What the guard has taken off the screen, so a run can report what it swallowed.</summary>
    private readonly List<string> _guardCleared = [];

    /// <summary>
    /// Whether the last thing the guard took off the screen was a compile error.
    ///
    /// The one piece of evidence that separates a test run stopped by a project that will not
    /// compile - which nothing can continue from, and which the debug poll clears - from a
    /// developer's own breakpoint inside a test, which is theirs and is never touched.
    ///
    /// Under the gate, like every read of this list: it is written from a watcher on a pool
    /// thread while request threads enumerate it.
    /// </summary>
    private bool GuardClearedACompileError()
    {
        // THE WATCH ANSWERS MOST OF THEM, and it is the one that answers this. `_guardCleared`
        // used to leave out a dialog raised by the request that is running - which a test run's
        // compile box always is - so asking only that list found nothing, every time, while the
        // log showed the watch answering the box on another thread two lines earlier. The list
        // carries the door's own sweeps too since 2026-08-28; the watch stays first because it
        // answers the boxes that never cross the sweep at all.
        if (Diagnostics.DialogWatch.AnsweredRecently("Compile error"))
        {
            return true;
        }

        lock (_dialogGate)
        {
            for (var at = _guardCleared.Count - 1; at >= 0 && at >= _guardCleared.Count - 3; at--)
            {
                if (_guardCleared[at].Contains("Compile error", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>
    /// Watches, briefly and on a pool thread, for a dialog this request raised. The delays
    /// are what makes attribution honest: a dialog appears after the command that opened it
    /// returns, and a dialog that appears when no request has just run is the developer's.
    /// </summary>
    private void RememberRaisedDialogs(HashSet<string> standingBefore, bool keep)
    {
        _ = Task.Run(
            async () =>
            {
                try
                {
                    foreach (var delay in DialogWatchDelaysMs)
                    {
                        await Task
                            .Delay(delay)
                            .ConfigureAwait(false);

                        foreach (var dialog in DialogWatch.Dialogs())
                        {
                            if (
                                _nativeExplorerUnlockProject is not null
                                    && dialog.Caption == _nativeUnlockPromptCaption
                            )
                            {
                                continue;
                            }

                            if (standingBefore.Contains(dialog.Window))
                            {
                                continue;
                            }

                            // Another request has just asked to keep what it opens: this is its
                            // dialog as likely as ours, and a kept one must not be swept.
                            if (
                                !keep
                                && Environment.TickCount64 - System.Threading.Interlocked.Read(ref _keepAskedAt)
                                    < KeepClaimWindowMs
                            )
                            {
                                continue;
                            }

                            bool noted;

                            lock (_dialogGate)
                            {
                                noted = keep ? _dialogsToKeep.Add(dialog.Window) : _dialogsWeRaised.Add(dialog.Window);

                                // Keeping wins over a claim made before this watch could look.
                                if (keep)
                                {
                                    _dialogsWeRaised.Remove(dialog.Window);
                                }
                            }

                            if (noted)
                            {
                                Log.Info(
                                    keep
                                        ? $"xlide api: keeping \"{dialog.Caption}\", as the request asked"
                                        : $"xlide api: a request raised \"{dialog.Caption}\"; "
                                            + "it will be cleared unless the request asked to keep it"
                                );
                            }
                        }
                    }
                }

                catch (Exception ex)
                {
                    Log.Error("xlide api: the dialog watch failed", ex);
                }
            }
        );
    }

    /// <summary>
    /// Whether a named claim holds right now, and what was actually seen. Read from the
    /// snapshots the reader thread publishes and from fields the host thread writes, so a
    /// claim can be tested while that thread is busy - which is exactly when a harness is
    /// waiting on one.
    /// </summary>
    private (bool Held, string Saw) EvaluateClaim(string claim, string? expected)
    {
        switch (claim)
        {
            case "stopped":
                return (_inBreak, _inBreak ? "stopped" : "running");

            case "running":
                return (!_inBreak, _inBreak ? "stopped" : "running");

            case "surfaceReady":
                return (_surfaceShown, _surfaceShown ? "ready" : "not ready");

            case "shownModule":
                {
                    var shown = _editorSurface?.Module;
                    return (
                        shown is not null
                            && (expected is null || shown.Equals(expected, StringComparison.OrdinalIgnoreCase)),
                        shown ?? "(none)"
                    );
                }

            // THE HOST'S ANSWER TO THE SAME QUESTION. `shownModule` above asks the surface what it
            // believes it is showing, which is this session's own record: useful, and not what Run,
            // Step and ToggleBreakpoint act on. Those act on the native active pane, so a claim
            // about where a command will land has to read the pane. Named separately rather than
            // changing what `shownModule` means, because a route that quietly starts answering a
            // different question breaks every caller that was right about the old one.
            case "nativeModule":
                {
                    // VBE objects live on the STA host thread; polling _editor directly from the
                    // HTTP pool thread crosses apartments without marshaling.
                    var (ok, active, error) = ReadNativeActiveModuleOnHost();

                    if (!ok)
                    {
                        return (false, error ?? "the active pane could not be read");
                    }

                    return (
                        active is not null
                            && (expected is null || active.Equals(expected, StringComparison.OrdinalIgnoreCase)),
                        active ?? "(no active pane)"
                    );
                }

            case "noDialogs":
                {
                    var standing = DialogWatch.Dialogs();
                    return (standing.Length == 0, standing.Length == 0 ? "none" : standing[0].Caption);
                }

            case "localsHas":
                {
                    var rows = _ghostReaders?.Locals?.Rows;
                    var names = rows is null
                        ? []
                        : rows
                            .Select(row => row.Expression)
                            .ToArray();
                    return (
                        expected is not null
                            && names.Any(name => name.Equals(expected, StringComparison.OrdinalIgnoreCase)),
                        names.Length == 0 ? "(no locals)" : string.Join(", ", names)
                    );
                }

            case "watchHas":
                {
                    var rows = _ghostReaders?.Watches;
                    var names = rows is null
                        ? []
                        : rows
                            .Select(row => row.Expression)
                            .ToArray();
                    return (
                        expected is not null
                            && names.Any(name => name.Equals(expected, StringComparison.OrdinalIgnoreCase)),
                        names.Length == 0 ? "(no watches)" : string.Join(", ", names)
                    );
                }

            case "problemFree":
                {
                    var total = _findings.Count + AttributeFindings().Count;
                    return (total == 0, total == 0 ? "none" : $"{total} finding(s)");
                }

            case "responsive":
                {
                    var age = PerfCounters.HeartbeatAgeMs;
                    return (age < 3000, $"{age}ms since the last poll");
                }

            default:
                return (false, $"unknown claim {claim}");
        }
    }

    /// <summary>
    /// Every claim <see cref="EvaluateClaim"/> answers, so the route can refuse a name it does not
    /// know instead of waiting for it to come true. One list rather than two: a vocabulary kept in
    /// the switch and repeated in a guard is a vocabulary that drifts.
    /// </summary>
    private static readonly string[] KnownClaims = [
        "stopped", "running", "surfaceReady", "shownModule", "nativeModule", "noDialogs", "localsHas", "watchHas",
        "problemFree", "responsive"
    ];

    /// <summary>
    /// An offset far enough back to hold roughly the requested number of lines. A journal
    /// wants the END of the log, and reading a megabyte to reach it would make the capture
    /// itself part of the problem it is capturing.
    /// </summary>
    private static long TailOffset(string path, int lines)
    {
        try
        {
            var length = new FileInfo(path).Length;

            // Lines here run long: timestamps, a level, a thread, and often a serialized
            // message. Two hundred characters apiece is a generous guess that errs towards
            // reading more than asked, which the line cap then trims.
            var guess = (long)lines * 200;
            return length > guess ? length - guess : 0;
        }

        catch
        {
            return 0;
        }
    }

    /// <summary>One read of the log from an offset, filtered, with the current end-of-file offset for the next read.</summary>
    private static (List<string> Lines, long Next) ReadLogSlice(string path, long since, string? match, int max)
    {
        using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);

        if (since > 0 && since <= file.Length)
        {
            file.Position = since;
        }

        // Next is always file.Length (not the byte offset of the last returned line): callers
        // bookmark "now" with `log?max=1` and then read new lines written after that point via
        // `log?since=<next>`. Returning an early line offset would rewind those callers to line 2.
        using var reader = new StreamReader(file, System.Text.Encoding.UTF8);
        var lines = new List<string>();

        while (reader.ReadLine() is { } line && lines.Count < max)
        {
            if (match is null || line.Contains(match, StringComparison.OrdinalIgnoreCase))
            {
                lines.Add(line);
            }
        }

        return (lines, file.Length);
    }

    /// <summary>
    /// A page script's answer, unwrapped as far as it is wrapped.
    ///
    /// The browser returns a result as JSON, so a script returning a string returns a QUOTED
    /// string; a script that builds its answer with JSON.stringify - which every useful one does,
    /// because that is how a structure crosses - returns it quoted twice. Unwrapping stops at the
    /// first thing that is not itself a JSON document, so a plain string stays a plain string.
    /// </summary>
    private static System.Text.Json.Nodes.JsonNode? Unwrap(string result)
    {
        System.Text.Json.Nodes.JsonNode? node;

        try
        {
            node = System.Text.Json.Nodes.JsonNode.Parse(result);
        }

        catch (System.Text.Json.JsonException)
        {
            return null;
        }

        for (var depth = 0; depth < 4; depth++)
        {
            if (node is not System.Text.Json.Nodes.JsonValue value || !value.TryGetValue<string>(out var inner))
            {
                break;
            }

            try
            {
                node = System.Text.Json.Nodes.JsonNode.Parse(inner);
            }

            catch (System.Text.Json.JsonException)
            {
                break;
            }
        }

        return node;
    }

    /// <summary>
    /// What to say - and do - when the host thread did not answer.
    ///
    /// A bare timeout is the least useful true statement an api can make, and the editor's
    /// commonest reason for one is a MODAL DIALOG: it owns the host thread until somebody
    /// answers it, and every route that needs that thread goes dark for as long as it stands
    /// (twice in one day, a probe left one up and the editor simply stopped). Window
    /// enumeration needs no host thread, so the door can still see what is in the way.
    ///
    /// A dialog that was NOT standing when this request began was raised by this request, and
    /// answering it is undoing our own mess, so it is dismissed. Only a SAFE button is ever
    /// pressed: Cancel, then Close, then No. Never OK, Yes, Save, Delete, or Run - a dialog
    /// nobody read must not be agreed with. A dialog that was already standing belongs to the
    /// developer and is only reported.
    ///
    /// THE REQUEST IS NOT RE-SENT. Dismissing the dialog releases the host thread, and the work
    /// this request asked for was queued before the dialog appeared, so what happens next is
    /// that the queued work is given three seconds to finish on its own. Retrying would run it
    /// twice. This comment said "retried once" for as long as it sat above the wrong method, and
    /// the reply carried a `retried` field that was the constant false to match.
    /// </summary>
    private (bool Ok, string? Name, string? Error) ReadNativeActiveModuleOnHost()
    {
        (bool Ok, string? Name, string? Error) Read()
        {
            try
            {
                using var activePane = _editor.GetObject("ActiveCodePane");
                using var codeModule = activePane?.GetObject("CodeModule");
                using var component = codeModule?.GetObject("Parent");
                return (true, component?.GetString("Name"), null);
            }

            catch (Exception ex)
            {
                return (false, null, $"the active pane could not be read ({ex.GetType().Name})");
            }
        }

        if (Environment.CurrentManagedThreadId == _hostThreadId)
        {
            return Read();
        }

        if (_editorSurface is not { } surface)
        {
            return (false, null, "the host thread is not available");
        }

        var done = new TaskCompletionSource
            < (bool Ok, string? Name, string? Error)
            > (TaskCreationOptions.RunContinuationsAsynchronously);

        if (!surface.RunOnHostThread(() => done.TrySetResult(Read())))
        {
            return (false, null, "the host thread is not available");
        }

        return done.Task.Wait(500) ? done.Task.Result : (false, null, "the host thread did not answer");
    }

    private static ApiServer.ApiReply AnswerBlockedRequest(
        HashSet<string> standingBefore,
        Task done,
        Func<string?> answerSoFar,
        bool keep,
        string? laneHolder = null,
        long laneHeldMs = 0
    ) => AnswerBlockedRequest(standingBefore, done, answerSoFar, keep, out _, laneHolder, laneHeldMs);

    private static ApiServer.ApiReply AnswerBlockedRequest(
        HashSet<string> standingBefore,
        Task done,
        Func<string?> answerSoFar,
        bool keep,
        out bool completed,
        string? laneHolder = null,
        long laneHeldMs = 0
    )
    {
        completed = false;
        var blocking = keep
            ? null
            : DialogWatch
                .Dialogs()
                .FirstOrDefault(row => !standingBefore.Contains(row.Window));

        if (blocking is null)
        {
            var standing = DialogWatch.Dialogs();

            /*
             * WHY IT DID NOT ANSWER, as far as this side can tell without it.
             *
             * "The host thread did not answer in time" is true and tells a caller nothing it can
             * act on. The commonest cause by far is the developer's own code RUNNING - a loop
             * with no exit condition owns that thread until it finishes, and this door's own
             * Break and Reset are marshalled onto the same thread, so they queue behind the very
             * thing they exist to stop. Measured 2026-08-24: `Do ... Loop` with no exit left
             * Excel not responding, every route timing out, and break and reset among them.
             *
             * The heartbeat is the evidence. It is stamped by the host thread's own tick, so an
             * old one means that thread has not been round its loop - which is exactly the
             * difference between a door that is broken and a door waiting behind running code.
             * A caller told that can act; a caller told "did not answer" cannot.
             *
             * The remedy is named because this door does not have one. Ctrl+Break is a keyboard
             * interrupt VBA's own pump handles, and nothing marshalled can substitute for it.
             */
            /*
             * OUR OWN WORK IS THE COMMONEST HOLDER, and blaming VBA for it sent an investigation
             * four hours the wrong way (#12). The debug poll stamps the heartbeat on the SAME
             * thread this door marshals onto, so a route of ours that runs long ages the
             * heartbeat past two seconds and then reads as "VBA is running your code" - with the
             * developer's project sitting idle in design mode. Measured 2026-08-29: `project`
             * over a hundred-component project held the thread for 6,359ms and every caller was
             * told to press Ctrl+Break.
             *
             * `laneHolder` is the truth when it is set: the route whose work is on the thread
             * right now, which is nearly always the caller's own previous request or a sibling.
             * It is named FIRST, and VBA is blamed only when nothing of ours holds the lane.
             */
            var asleep = PerfCounters.HeartbeatAgeMs;
            var why = laneHolder is { Length: > 0 } holder
                ? $"the host thread is busy inside this door's own '{holder}' work, {laneHeldMs}ms "
                    + "so far. Nothing is stuck: that route is taking longer than the three-second "
                    + "budget a request waits, which a large project can do on its own. Ask again, "
                    + "or give the caller a longer wait."
                : asleep > 2000
                    ? $"the host thread has not answered for {asleep}ms. That usually means VBA is "
                        + "running your code - a loop with no exit owns the editor's thread until it "
                        + "ends, and this door's own Break and Reset need that same thread, so they "
                        + "cannot interrupt it. Press Ctrl+Break in the editor."
                    : "the host thread did not answer in time";

            return ApiServer.ApiReply.Json(
                System.Text.Json.JsonSerializer.Serialize(
                    new DebugBlockedReply(
                        Error: why,
                        HeartbeatAgeMs: asleep,
                        BlockedBy: standing.Length > 0 ? standing[0].Caption : null,
                        Buttons: standing.Length > 0 ? standing[0].Buttons : [],
                        Dismissed: null
                    ),
                    DebugJsonContext.Default.DebugBlockedReply
                )
            );
        }

        var safe = DialogWatch.SafeAnswerFor(blocking);
        var pressed = safe is not null && DialogWatch.DismissWindow(blocking.Window, safe) ? safe : null;

        Log.Info(
            pressed is null
                ? $"xlide api: \"{blocking.Caption}\" is blocking the host thread and has no safe button"
                : $"xlide api: \"{blocking.Caption}\" was raised by this request; answered with {pressed}"
        );

        // The dismissal releases the host thread, and the work this request asked for was
        // queued before the dialog appeared, so it may complete on its own.
        completed = pressed is not null && done.Wait(TimeSpan.FromSeconds(3));

        return completed && answerSoFar() is { } answer
            ? ApiServer.ApiReply.Json(answer)
            : ApiServer.ApiReply.Json(
                System.Text.Json.JsonSerializer.Serialize(
                    new DebugBlockedReply(
                        Error: pressed is null
                            ? "a dialog this request raised is blocking the host thread, and it has no safe button to press"
                            : "a dialog this request raised was dismissed, but the request did not finish",
                        HeartbeatAgeMs: PerfCounters.HeartbeatAgeMs,
                        BlockedBy: blocking.Caption,
                        Buttons: blocking.Buttons,
                        Dismissed: pressed
                    ),
                    DebugJsonContext.Default.DebugBlockedReply
                )
            );
    }

    /// <summary>
    /// Answers one request, with everything it writes attributed to whoever asked.
    ///
    /// A write through this door is never the developer at the keyboard - it is a program, whether
    /// or not it says which. `by=` names the caller and is what makes a change log worth reading
    /// once two agents are working; without it the honest record is that something wrote and did
    /// not say who, which is exactly what `unattributed` means.
    /// </summary>
}
