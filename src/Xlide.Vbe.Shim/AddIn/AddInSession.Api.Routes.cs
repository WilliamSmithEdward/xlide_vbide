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
    private ApiServer.ApiReply AnswerApiRequest(ApiServer.ApiRequest request)
    {
        // Sweep FIRST, before the routes that answer without the host thread.
        //
        // The sweep used to sit below them, which read as "every request heals first" and was
        // not: dialogs, dismiss and guard all return before reaching it, and those are exactly
        // the routes a caller uses while something is standing. Armed and watching, the guard
        // therefore never ran once - fourteen seconds of polling with a modal on screen and an
        // empty cleared list (2026-08-07).
        //
        // The heartbeat is no help here and this is why it cannot be the trigger: a VBA modal
        // PUMPS messages, so the host thread kept answering in under 140ms the whole time it was
        // blocked. What is standing is the only evidence that something is standing.
        ClearDialogsWeRaised();

        // THE HOST-FREE ROUTES ANSWER THEIR OWN REFUSALS. assert and dismiss exist precisely so
        // a caller can get an answer while a modal owns the host thread - and their argument
        // guards sat on their switch cases, so a call with a missing argument fell out of the
        // switch and was marshalled to the very thread these routes exist to avoid: dismiss
        // with no button, made while a dialog stood, timed out instead of saying "button?".
        // The refusal happens here, before the switch, on the pool thread (the audit's B19).
        // guard needs no twin: its case carries no argument guard, so it always answers.
        if (
            request.Route == "assert"
            && !(request.Query.TryGetValue("that", out var assertClaim) && assertClaim.Length > 0)
        )
        {
            return ApiError($"assert needs that=<claim>; known claims are {string.Join(", ", KnownClaims)}");
        }

        if (
            request.Route == "dismiss"
            && !(request.Query.TryGetValue("button", out var dismissButton) && dismissButton.Length > 0)
        )
        {
            return ApiError("dismiss needs button=<label>, and takes caption=<title> to pick between dialogs");
        }

        // EXPORT FLUSHES THE DESIGNERS FIRST (the owner, 2026-08-19): the designer's document
        // is the transaction log and the form only catches up on a save, so an export that
        // skipped the save shipped the LAST save - the same bug Run had, fixed by the same
        // rule. Pool-side because applying needs the page to pump; the sync dialog's own path
        // makes the same call page-side before it sends. A page that is not up has no dirty
        // designers, so a failed script is a clean continue - and a document that REFUSES to
        // apply stops the export and says why, exactly as it stops a run.
        if (
            request.Route == "sync"
            && request.Query.TryGetValue("direction", out var syncFlushDirection)
            && string.Equals(syncFlushDirection, "export", StringComparison.OrdinalIgnoreCase)
        )
        {
            var flushed = RunPageScript("window.xlideUi.act('designerSaveDirty', {})", null, 20000);

            if (flushed.Error is null && FlushRefusal(flushed.Result) is { } refusal)
            {
                return ApiError($"the export did not run: a designer document refuses to apply - {refusal}");
            }
        }

        if (TryAnswerDiagnosticsRoute(request) is { } diagnosticsReply)
        {
            return diagnosticsReply;
        }

        if (TryAnswerUiRoute(request) is { } uiReply)
        {
            return uiReply;
        }

        if (TryAnswerEngineRoute(request) is { } engineReply)
        {
            return engineReply;
        }

        var host = _editorSurface;

        if (host is null)
        {
            return ApiError("The editor is still starting. Try again in a moment.");
        }

        // The sweep already ran, at the top of this method, so every route heals - including the
        // ones that answer without the host thread and used to return before reaching it. A modal
        // this door raised earlier may still be standing, and waiting for a timeout to notice is
        // the wrong instrument: a VBA modal PUMPS messages, so marshaled work still runs and no
        // timeout ever comes (measured 2026-08-06 - state answered normally while the Macros
        // dialog owned the editor), while the developer is looking at a stuck editor throughout.

        // What was already standing before this request. Anything that appears while it is
        // in flight was raised BY it, and only those may be answered automatically: a dialog
        // the developer opened is theirs, and closing it under them would be worse than any
        // hang. See the timeout path below.
        //
        // TIMED, because this snapshot is on the critical path of every marshaled request and
        // it reads OTHER processes' windows. A cross-process window text read is a SendMessage
        // under the skin, and one aimed at a thread that is not pumping blocks the caller - so
        // this line, which needs no host thread in principle, can hold a request before it ever
        // reaches the queue. That is one of the two ways #12's freeze could keep the marshal
        // queue idle while `project` times out (measured: depth 0 and both queue ages climbing
        // in lockstep for 100+ seconds), and the trace below tells them apart.
        var snapshotBegan = Environment.TickCount64;
        var standingBefore = DialogWatch
            .Dialogs()
            .Select(row => row.Window)
            .ToHashSet(StringComparer.Ordinal);

        // Said BEFORE the request runs, so the watch an earlier request left behind knows the
        // dialog about to appear is spoken for. See _keepAskedAt.
        if (request.Query.ContainsKey("keep"))
        {
            System.Threading.Interlocked.Exchange(ref _keepAskedAt, Environment.TickCount64);
        }

        var snapshotMs = Environment.TickCount64 - snapshotBegan;

        // WHEN the crossing began, which is what the timeout trace compares the queue's enqueue
        // age against. Comparing the age against a BEFORE reading is the obvious thing and it is
        // wrong - ages grow with the clock, so after a three-second wait the age always exceeds
        // whatever was read first, and the trace reported "enqueued NO" for a request whose own
        // action was demonstrably queued and drained (caught by breaking it on purpose, 2026-08-29).
        // An enqueue that happened during this crossing has an age no larger than the crossing's
        // own elapsed time, which is true whatever the clock has done.
        var crossingBegan = Environment.TickCount64;

        // Probe the WebView2 boot black box off the STA thread before crossing for `doctor`,
        // because RunPageScriptOnce refuses when invoked directly on _hostThreadId.
        (
            string? Error,
            bool Asked
        )? preProbedPageError = null;

        if (
            request.Route == "doctor"
            && Environment.CurrentManagedThreadId != _hostThreadId
            && _editorSurface is { PageBuildStamp: null, FirstPageError: null }
        )
        {
            preProbedPageError = AskPageForItsError();
        }

        // The crossing samples PerfCounters.Marshal itself: every marshaled request doubles as
        // a probe of the host thread's responsiveness, and the stats route serves the sample.
        string? answer = null;
        var crossing = CrossToHost(
            host,
            () =>
            {
                // THE LANE'S OWN EYES. One work item that will not finish starves every request
                // behind it while the heartbeat ticks on - a door dark for four minutes was read
                // as "VBA is running your code" when the holder was a reload's teardown, and
                // nothing anywhere could name it (#12, chaos seed 2009959200). The route is
                // recorded while its work is ON the thread, `stats` serves it without needing
                // that thread, and a hold past five seconds writes itself into the log so a
                // post-mortem needs no live observer.
                _laneHolder = request.Route;
                System.Threading.Interlocked.Exchange(ref _laneHeldSince, Environment.TickCount64);

                try
                {
                    answer = AnswerDebugRequestOnHost(request, preProbedPageError);
                }

                catch (Exception ex)
                {
                    answer = HostError($"{ex.GetType().Name}: {ex.Message}");
                }

                finally
                {
                    var heldMs = Environment.TickCount64 - System.Threading.Interlocked.Read(ref _laneHeldSince);

                    if (heldMs > 5000)
                    {
                        Log.Info($"marshal: '{request.Route}' held the host lane for {heldMs}ms");
                    }

                    _laneHolder = null;
                }
            }
        );

        // Whatever appeared while this request ran, the door raised - and the dangerous case
        // is the one that ANSWERS successfully and leaves a modal standing behind it: Run
        // with the caret outside a procedure returns "ran" and then opens the Macros dialog,
        // which owns the host thread from that moment on. Recording it here is what lets the
        // NEXT request heal instead of timing out forever.
        // Keep and sweep are the same watch with different destinations. Asking synchronously
        // whether this request raised a dialog does not work - it lands after the request
        // returns, which is why the watch is delayed at all - and a synchronous keep check
        // therefore protected nothing: References opened with keep=1 and was swept anyway
        // (2026-08-06).
        RememberRaisedDialogs(standingBefore, keep: request.Query.ContainsKey("keep"));

        if (crossing.Answered && answer is not null)
        {
            return ApiServer.ApiReply.Json(answer);
        }

        // Never queued: answer at once and say the true thing. The old path waited the whole
        // budget and then blamed VBA for work that had gone nowhere.
        if (!crossing.Queued)
        {
            Log.Info($"marshal: '{request.Route}' was not queued - the surface has no overlay");
            return ApiError(
                "the editor surface has no window to run work on, so nothing was run - "
                    + "the session is shutting down or the surface is being rebuilt"
            );
        }

        /*
         * THE TIMEOUT SAYS WHERE THE TIME WENT, because "the host thread did not answer" is the
         * least useful true statement this door makes, and #12 is the proof: a four-minute
         * freeze where the busy message blamed VBA, the marshal queue was measurably idle
         * (depth 0, both ages climbing in lockstep), and nothing recorded what the request
         * itself had done. One line at the one moment it matters, so a post-mortem reads the
         * answer instead of inferring it:
         *
         *   snapshot     how long the pre-crossing dialog read took - a cross-process window
         *                read blocking is a hold BEFORE the queue, invisible to every other eye
         *   enqueued     whether this request's own action reached the queue at all
         *   depth/ages   the queue as it stands now
         *   heartbeat    what the busy message is about to blame
         */
        var queueAfter = host.MarshalQueueState();
        var crossingMs = Environment.TickCount64 - crossingBegan;
        var enqueued = queueAfter.LastEnqueueAgeMs >= 0 && queueAfter.LastEnqueueAgeMs <= crossingMs;
        Log.Info(
            $"marshal: '{request.Route}' timed out - snapshot {snapshotMs}ms, "
                + $"enqueued {(enqueued ? "yes" : "NO")}, depth {queueAfter.Depth}, "
                + $"drain age {queueAfter.LastDrainAgeMs}ms, enqueue age {queueAfter.LastEnqueueAgeMs}ms, "
                + $"heartbeat {PerfCounters.HeartbeatAgeMs}ms"
        );

        // A request that asked to keep what it opens is not rescued from it: opening a modal
        // was the point, and the caller dismisses it when finished. The lane's holder rides
        // along so the refusal can name our own long-running route instead of blaming VBA.
        var holderNow = _laneHolder;
        return AnswerBlockedRequest(
            standingBefore,
            crossing.Done,
            () => answer,
            request.Query.ContainsKey("keep"),
            holderNow,
            holderNow is null ? 0 : Environment.TickCount64 - System.Threading.Interlocked.Read(ref _laneHeldSince)
        );
    }

    /// <summary>
    /// Dialogs this door is answerable for: they were absent when a request began and present
    /// in the moments after it, so that request raised them.
    ///
    /// Attribution took three tries and the failures are the design. A snapshot taken as the
    /// request ends catches nothing, because a dialog arrives microseconds after the command
    /// returns - Run answers "ran" and the Macros dialog comes next. Comparing against
    /// "whatever was standing when the door last looked" then swept a dialog the DEVELOPER
    /// had opened between requests, which is the one outcome worth avoiding entirely
    /// (measured 2026-08-06: an Add Watch opened by hand was cancelled underneath). What
    /// works is watching for a short while AFTER each request, on a pool thread, and owning
    /// only what appears in that window.
    /// </summary>
    private readonly HashSet<string> _dialogsWeRaised = new(StringComparer.Ordinal);
    private readonly Lock _dialogGate = new();

    /// <summary>How long after a request a dialog may appear and still be counted as its doing.</summary>
    private static readonly int[] DialogWatchDelaysMs = [250, 750, 1750];

    /// <summary>
    /// Answers any dialog that appeared while this door was working, with a SAFE button:
    /// Cancel, then Close, then No. Never OK, Yes, Save, Delete, or Run - a dialog nobody
    /// read must not be agreed with, and every safe button means "as you were".
    ///
    /// Two conditions, both required. The dialog must have appeared since the door last
    /// looked, and the host thread must have stopped ticking for three seconds - a poll that
    /// is still running means nothing is wedged and nothing needs rescuing. A dialog the
    /// developer opened while the door was idle is in the snapshot already and is left alone,
    /// however long it stands.
    /// </summary>
}
