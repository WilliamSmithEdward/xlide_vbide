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
    private ApiServer? _apiServer;

    /// <summary>
    /// The host UI thread, captured at construction (OnConnection runs there). Two doors need
    /// it: CrossToHost goes inline instead of deadlocking when a request is ALREADY on the host
    /// thread - which is every request through the inside door - and RunPageScriptOnce refuses
    /// there, because a page script's answer arrives by the very pump that thread would be
    /// blocking to wait.
    /// </summary>
    private readonly int _hostThreadId = Environment.CurrentManagedThreadId;

    /// <summary>The in-process door, held so its COM wrapper outlives every caller.</summary>
    private InsideDoor? _insideDoor;
    private Com.DispatchObject? _insideDoorRef;

    private static ApiServer.ApiReply ApiError(string error) => ApiServer.ApiReply.Json(HostError(error));

    /// <summary>
    /// The error reply as the ON-HOST switch answers it: the serialized string, because
    /// AnswerDebugRequestOnHost returns strings and the dispatch wraps them. This existing
    /// as a name is what stops the serializer call being spelled out at every refusal -
    /// it was spelled out twenty-eight times (the audit's B13). ApiError above is the
    /// pool-side wrapping of the same convention.
    /// </summary>
    private static string HostError(string error) =>
        System.Text.Json.JsonSerializer.Serialize(new DebugErrorReply(error), DebugJsonContext.Default.DebugErrorReply);

    /// <summary>The bare "it ran" the on-host action routes answer when the act itself is the
    /// whole story. Anything with an outcome to report builds its reply by hand.</summary>
    private static string HostOk(string detail = "") =>
        System.Text.Json.JsonSerializer.Serialize(
            new DebugCommandReply(true, 0, detail),
            DebugJsonContext.Default.DebugCommandReply
        );

    /// <summary>
    /// The root the agent routes build their advertised URLs on. Null only if the HTTP door
    /// failed to start while the in-process door still serves - a caller there gets URLs that
    /// say so rather than URLs that dangle.
    /// </summary>
    private string AgentBaseUrl() => _apiServer?.BaseUrl ?? "http://(the-http-door-did-not-start)";

    /// <summary>
    /// The designerSaveDirty act's refusal, or null when every dirty document applied. The act
    /// answers did:false with its refusals in detail; anything unparseable is read as clean,
    /// because the flush must never turn a working export into a refusal about JSON.
    /// </summary>
    private static string? FlushRefusal(string actAnswer)
    {
        try
        {
            using var parsed = System.Text.Json.JsonDocument.Parse(actAnswer);
            var root = parsed.RootElement;

            if (root.ValueKind == System.Text.Json.JsonValueKind.String)
            {
                using var inner = System.Text.Json.JsonDocument.Parse(root.GetString() ?? "{}");
                return RefusalOf(inner.RootElement);
            }

            return RefusalOf(root);

            static string? RefusalOf(System.Text.Json.JsonElement act) =>
                act.TryGetProperty("did", out var did)
                    && did.ValueKind == System.Text.Json.JsonValueKind.False
                    && act.TryGetProperty("detail", out var detail)
                    ? detail.GetString() ?? "a designer document refused to apply"
                    : null;
        }

        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>When the running shim was built, the same reading doctor reports.</summary>
    private static string ShimBuiltUtc()
    {
        var directory = Interop.ShimModule.Directory;
        var shim = directory is null ? null : Path.Combine(directory, "Xlide.Vbe.Shim.dll");
        return shim is not null && File.Exists(shim)
            ? File
                .GetLastWriteTimeUtc(shim)
                .ToString("O")
            : "unknown";
    }

    /// <summary>
    /// Puts the in-process door where running code can pick it up: the Running Object Table,
    /// under its own ProgID, so `GetObject(, "Xlide.Api")` answers from VBA and
    /// GetActiveObject("Xlide.Api") from any automation client.
    ///
    /// THE ROT IS THE DOOR'S ADDRESS BECAUSE THE OBVIOUS ADDRESS DOES NOT EXIST. This add-in is
    /// a VBE add-in, and `Application.COMAddIns` holds only OFFICE add-ins - measured 2026-08-18:
    /// PowerMap, DataStreamer, PowerPivot, and no VBE add-in at all. The VBE's own collection
    /// (`Application.VBE.AddIns(...).Object`) is reachable only through Application.VBE, which
    /// the trust switch gates - so a door hung there could never be found by the very callers it
    /// is for. The ROT is how Excel itself is found (`GetObject(, "Excel.Application")`), needs
    /// no traversal, and inherits that mechanism's one ambiguity: with several instances
    /// running, GetObject binds ONE of them - the agent reply carries `pid`, which is how a
    /// caller checks it got the session it meant.
    ///
    /// The add-in's own `Object` property is still tried, best effort, for callers that do
    /// hold the VBE - and this VBE refuses it BOTH ways (reference put and ordinary put,
    /// measured 2026-08-18), so today the attempt only writes a log line. It stays because it
    /// costs one call, the log records the truth, and a host that ever accepts it gains a
    /// second address for free. The ROT is the door's real address either way.
    /// </summary>
    private void OfferInsideDoor()
    {
        try
        {
            var door = new InsideDoor(AnswerInsideRequest);
            var unknown = Com.ComRuntime.Wrappers.GetOrCreateComInterfaceForObject(
                door,
                System.Runtime.InteropServices.CreateComInterfaceFlags.None
            );

            var wrapper = Com.DispatchObject.Attach(unknown);

            if (wrapper is null)
            {
                // DispatchObject.Attach takes ownership of unknown and releases it when null is returned.
                Log.Info("inside door: our own object did not answer as dispatch; not offered");
                return;
            }

            RetireInsideDoor();
            _insideDoor = door;
            _insideDoorRef = wrapper;

            // The ProgID -> CLSID mapping GetObject resolves through. HKCU, rewritten by every
            // session and left in place at retirement - see RetireInsideDoor for why deleting
            // it broke the other Excel.
            using (var classes = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(
                $@"Software\Classes\{Core.ProductIdentity.ApiProgId}\CLSID"
            ))
            {
                classes.SetValue(null, $"{{{Core.ProductIdentity.ApiClsid}}}");
            }

            var classId = new Guid(Core.ProductIdentity.ApiClsid);
            var registered = RegisterActiveObject(wrapper.Pointer, in classId, 0, out _insideDoorRotTicket);

            if (registered == HResult.Ok)
            {
                Log.Info($"inside door: GetObject(, \"{Core.ProductIdentity.ApiProgId}\") answers");
            }

            else
            {
                _insideDoorRotTicket = 0;
                Log.Info($"inside door: the running object table refused (0x{registered:X8})");
            }

            // Best effort, and genuinely secondary: only trust-holding callers can traverse to it.
            if (_addIn is not null)
            {
                try
                {
                    _addIn.SetObjectByValue("Object", wrapper);
                    Log.Info("inside door: the add-in's Object property answers too");
                }

                catch (Exception ex)
                {
                    Log.Info($"inside door: the add-in refused its Object property ({ex.GetType().Name})");
                }
            }
        }

        catch (Exception ex)
        {
            Log.Info($"inside door: could not be offered ({ex.GetType().Name}: {ex.Message})");
        }
    }

    /// <summary>
    /// Takes the door back down: out of the ROT and off the add-in. The ProgID -> CLSID key in
    /// HKCU\Software\Classes deliberately STAYS: with two Excels running, the first session to
    /// stop would otherwise delete the mapping out from under the survivor, and every
    /// `GetObject(, "Xlide.Api")` on the machine would fail until some later session start
    /// rewrote it (found in the 2026-08-19 hunt). A mapping with no running instance behind it
    /// refuses GetObject exactly the way no mapping does, so leaving it costs nothing.
    /// </summary>
    private void RetireInsideDoor()
    {
        if (_insideDoorRotTicket != 0)
        {
            _ = RevokeActiveObject(_insideDoorRotTicket, 0);
            _insideDoorRotTicket = 0;
        }

        if (_insideDoorRef is not null && _addIn is not null)
        {
            try
            {
                _addIn.ClearObject("Object");
            }

            catch (Exception)
            {
                // The put may never have landed; a refused clear says nothing new.
            }
        }

        _insideDoorRef?.Dispose();
        _insideDoorRef = null;
        _insideDoor = null;
    }

    private uint _insideDoorRotTicket;

    [System.Runtime.InteropServices.LibraryImport("oleaut32.dll")]
    private static partial int RegisterActiveObject(nint unknown, in Guid classId, uint flags, out uint ticket);

    [System.Runtime.InteropServices.LibraryImport("oleaut32.dll")]
    private static partial int RevokeActiveObject(uint ticket, nint reserved);

    /// <summary>
    /// One inside-door request: policy first, then the same switch the HTTP door serves.
    ///
    /// The one policy is THREADING, not trust: page routes refuse fast because they could only
    /// ever time out here (see RunPageScriptOnce). The door deliberately does not gate on the
    /// host's "Trust access to the VBA project object model" switch - the owner's call,
    /// 2026-08-18: the end-user experience must not require a Trust Center trip, and the gate
    /// protected nothing while the HTTP door beside it answers the same routes for any local
    /// caller without ever reading that switch.
    /// </summary>
    private string AnswerInsideRequest(string target, string body)
    {
        /*
         * ONE NAME REACHES EVERY SESSION (the owner, 2026-08-19: "i don't like the rot door
         * limitation"). GetObject binds one registration however many hosts are live - the
         * first, then the survivor - so whoever holds the name FEDERATES: a target opening
         * `@who/` names another session, resolved against the discovery files and proxied to
         * that session's own HTTP door with its own key. `@word/state` from Excel's door
         * answers Word's state; `@12345/agent` addresses a pid exactly. Request("sessions")
         * lists the fleet. A self-address just serves locally, and a proxied route escapes
         * this door's host-thread limits for free - the peer answers on its own pool.
         */
        var trimmed = target
            .Trim()
            .TrimStart('/');

        if (trimmed.StartsWith('@'))
        {
            var slash = trimmed.IndexOf('/', StringComparison.Ordinal);

            if (slash <= 1)
            {
                return HostError(
                    "@ addresses another session and takes its route after the slash: "
                        + "Request(\"@word/state\"), Request(\"@12345/agent\"). Request(\"sessions\") lists them."
                );
            }

            return AnswerAddressedRequest(trimmed[1..slash], trimmed[(slash + 1)..], body);
        }

        // The route and its query, the same split the HTTP door reads from a URL - kept tiny
        // and local because the HTTP parse is entangled with the token prefix this door has no
        // need of.
        var route = target;
        var query = new Dictionary<string, string>(StringComparer.Ordinal);
        var mark = target.IndexOf('?', StringComparison.Ordinal);

        if (mark >= 0)
        {
            route = target[..mark];

            try
            {
                foreach (var pair in target[(mark + 1)..].Split('&'))
                {
                    var eq = pair.IndexOf('=', StringComparison.Ordinal);

                    if (eq > 0)
                    {
                        query[Uri.UnescapeDataString(pair[..eq])] = Uri.UnescapeDataString(pair[(eq + 1)..]);
                    }
                }
            }

            catch (UriFormatException)
            {
                return HostError("Malformed percent-encoding in query string.");
            }
        }

        route = route
            .Trim()
            .TrimStart('/');

        if (route.Length == 0)
        {
            return HostError(
                "Request takes a route, e.g. Request(\"agent\") - Request(\"agent/routes\") "
                    + "lists them all, and Request(\"@word/state\") reaches another live session "
                    + "(Request(\"sessions\") lists those)"
            );
        }

        if (AgentGuide.PolicyOf(route) == AgentGuide.DoorPolicy.HttpOnly)
        {
            return HostError(
                $"'{route}' answers only at the HTTP door ({AgentBaseUrl()}): it waits on "
                    + "work only a pumping host thread can finish, and this call is standing on "
                    + "that thread. Request(\"agent/routes\") says which door each route answers."
            );
        }

        // A DESIGNATED DEVIATION from the HTTP door: assert defaults to timeoutMs=0 here. Its
        // wait polls HOST state, and an inside caller is standing on the host thread - so from
        // this door a false claim can never become true by waiting; it can only hold Excel
        // frozen for the whole default ten seconds and then answer what one look would have
        // answered at once. A caller that names a timeout on purpose keeps it, and burning it
        // is then a choice. timeoutMs=0 evaluates the claim exactly once.
        if (route == "assert" && !query.ContainsKey("timeoutMs"))
        {
            query["timeoutMs"] = "0";
        }

        var reply = AnswerApiRequest(new ApiServer.ApiRequest(route, query, body));

        return reply.ContentType.StartsWith("application/json", StringComparison.Ordinal)
            ? System.Text.Encoding.UTF8.GetString(reply.Bytes)
            : HostError($"'{route}' answers {reply.ContentType}, which only the HTTP door can carry");
    }

    /// <summary>
    /// Every live session's discovery facts, self included: pid and host for naming, port and
    /// token for the `@` proxy's own use. Dead pids are skipped the way the discovery sweep
    /// buries them; an unreadable file is a session mid-write and is skipped the same.
    /// </summary>
    private static List<(int Pid, string Host, string StartedAt, int Port, string Token)> LiveSessions()
    {
        var fleet = new List<(int, string, string, int, string)>();
        var directory = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            Core.ProductIdentity.DataFolderName
        );

        if (!Directory.Exists(directory))
        {
            return fleet;
        }

        foreach (var file in Directory.EnumerateFiles(directory, "xlide-api-*.json"))
        {
            try
            {
                using var parsed = JsonDocument.Parse(File.ReadAllText(file));
                var root = parsed.RootElement;
                var pid = root
                    .GetProperty("pid")
                    .GetInt32();

                if (pid != Environment.ProcessId)
                {
                    using var alive = System.Diagnostics.Process.GetProcessById(pid);
                }

                fleet.Add(
                    (
                        pid,
                        root.TryGetProperty("host", out var host) ? host.GetString() ?? "excel" : "excel",
                        root.TryGetProperty("startedAt", out var started) ? started.GetString() ?? "" : "",
                        root
                            .GetProperty("port")
                            .GetInt32(),
                        root
                            .GetProperty("token")
                            .GetString()
                            ?? ""
                    )
                );
            }

            catch
            {
                // A corpse or a file mid-write; the fleet is what answers, not what lingers.
            }
        }

        fleet.Sort((left, right) => left.Item1.CompareTo(right.Item1));
        return fleet;
    }

    private static readonly System.Net.Http.HttpClient PeerDoor = new() { Timeout = Timeout.InfiniteTimeSpan };

    private static TimeSpan ResolvePeerDoorTimeout(string target)
    {
        var route = target;
        var mark = target.IndexOf('?', StringComparison.Ordinal);

        if (mark >= 0)
        {
            route = target[..mark];

            foreach (var pair in target[(mark + 1)..].Split('&'))
            {
                var eq = pair.IndexOf('=', StringComparison.Ordinal);

                if (eq <= 0)
                {
                    continue;
                }

                string key;
                string val;

                try
                {
                    key = Uri.UnescapeDataString(pair[..eq]);
                    val = Uri.UnescapeDataString(pair[(eq + 1)..]);
                }

                catch (UriFormatException)
                {
                    continue;
                }

                if (
                    string.Equals(key, "waitMs", StringComparison.OrdinalIgnoreCase) && int.TryParse(val, out var asked)
                )
                {
                    return TimeSpan.FromMilliseconds(Math.Clamp(asked, 100, 120_000) + 2000);
                }
            }
        }

        route = route
            .Trim()
            .TrimStart('/');
        return route.Equals("powerquery", StringComparison.OrdinalIgnoreCase)
            || route.Equals("tests", StringComparison.OrdinalIgnoreCase)
            || route.Equals("scm", StringComparison.OrdinalIgnoreCase)
            ? TimeSpan.FromSeconds(30)
            : TimeSpan.FromSeconds(4);
    }

    /// <summary>
    /// The `@` proxy: resolves `who` (a pid, or a host name like word) against the live fleet
    /// and forwards the request to that session's HTTP door. Self-addresses serve locally.
    /// The peer's token travels in the URL it already lives in and is never echoed to the
    /// caller; a body makes the forward a POST, its absence a GET, which is the split every
    /// route table row documents.
    /// </summary>
    private string AnswerAddressedRequest(string who, string target, string body)
    {
        var fleet = LiveSessions();
        List<(int Pid, string Host, string StartedAt, int Port, string Token)> matches;

        if (int.TryParse(who, out var wantedPid))
        {
            matches = fleet.FindAll(one => one.Pid == wantedPid);
        }

        else
        {
            matches = fleet.FindAll(one => string.Equals(one.Host, who, StringComparison.OrdinalIgnoreCase));
        }

        if (matches.Count == 0)
        {
            var known = fleet.Count == 0
                ? "none are live"
                : string.Join(", ", fleet.ConvertAll(one => $"{one.Host} (pid {one.Pid})"));
            return HostError($"@{who}: no live session answers to that; {known}");
        }

        if (matches.Count > 1)
        {
            var pids = string.Join(", ", matches.ConvertAll(one => one.Pid.ToString()));
            return HostError($"@{who} is {matches.Count} sessions (pids {pids}); address one by pid");
        }

        // ONE HOP, designated. A nested address would recurse here once per prefix on a
        // self-address - a caller stacking thousands of `@pid/` prefixes would overflow the
        // stack ON THE HOST THREAD and take the host with it - and on a peer it would arrive
        // at an HTTP door that has never heard of `@` and answer a riddle. A hop that lands
        // is a session; sessions do not forward.
        if (
            target
                .TrimStart('/')
                .StartsWith('@')
        )
        {
            return HostError(
                $"@{who}: the address takes ONE hop - name the final session directly "
                    + "(Request(\"sessions\") lists them all)"
            );
        }

        var found = matches[0];

        if (found.Pid == Environment.ProcessId)
        {
            return AnswerInsideRequest(target, body);
        }

        try
        {
            var url = $"http://127.0.0.1:{found.Port}/{found.Token}/{target}";
            using var request = new System.Net.Http.HttpRequestMessage(
                body.Length > 0 ? System.Net.Http.HttpMethod.Post : System.Net.Http.HttpMethod.Get,
                url
            );

            if (body.Length > 0)
            {
                request.Content = new System.Net.Http.StringContent(
                    body,
                    System.Text.Encoding.UTF8,
                    "application/json"
                );
            }

            using var cts = new CancellationTokenSource(ResolvePeerDoorTimeout(target));
            using var response = PeerDoor
                .SendAsync(request, cts.Token)
                .GetAwaiter()
                .GetResult();
            var contentType = response.Content.Headers.ContentType?.MediaType ?? "";
            using var reader = new StreamReader(response.Content.ReadAsStream(), System.Text.Encoding.UTF8);
            var answer = reader.ReadToEnd();
            return contentType.StartsWith("application/json", StringComparison.Ordinal)
                ? answer
                : HostError($"@{who}: '{target}' answers {contentType}, which only the HTTP door can carry");
        }

        catch (Exception ex)
        {
            return HostError(
                $"@{who} (pid {found.Pid}) did not answer: {ex.GetType().Name}. "
                    + "The session may be mid-teardown; Request(\"sessions\") re-lists the fleet."
            );
        }
    }

    /// <summary>Shapes a page script's answer the one way every eval-style route answers it:
    /// the script's error verbatim, or the answer with its result unwrapped for the caller.</summary>
    private static ApiServer.ApiReply PageReply((bool Answered, int ErrorCode, string Result, string? Error) ran) =>
        ran.Error is { } error
            ? ApiError(error)
            : ApiServer.ApiReply.Json(
                System.Text.Json.JsonSerializer.Serialize(
                    new DebugEvalReply(ran.Answered, ran.ErrorCode, ran.Result, Unwrap(ran.Result)),
                    DebugJsonContext.Default.DebugEvalReply
                )
            );

    /// <summary>
    /// Polls until the page's bridge answers, for the routes that just tore the page down and
    /// must not report on the page that is going away. Ready is the page's own word for it: a
    /// page part way through booting can run script and still have no bridge.
    /// </summary>
    private bool WaitForWorkspace(long budgetMs)
    {
        var began = Environment.TickCount64;

        while (Environment.TickCount64 - began < budgetMs)
        {
            Thread.Sleep(150);
            var probe = RunPageScript("!!(window.xlideBridge && window.xlideBridge.workspace)", null, 1500);

            if (probe.Error is null && probe.Result.Trim() == "true")
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>Min, median, p95 and max over the samples - the one quantile convention, so the
    /// bench and trip routes cannot come to mean two different things by p95.</summary>
    private static ApiServer.ApiReply BenchReply(string what, List<double> samples, string detail)
    {
        var ordered = samples
            .OrderBy(one => one)
            .ToArray();
        return ApiServer.ApiReply.Json(
            System.Text.Json.JsonSerializer.Serialize(
                new DebugBenchReply(
                    what,
                    ordered.Length,
                    ordered[0],
                    ordered[ordered.Length / 2],
                    ordered[Math.Min(ordered.Length - 1, (int)(ordered.Length * 0.95))],
                    ordered[^1],
                    [.. samples],
                    detail
                ),
                DebugJsonContext.Default.DebugBenchReply
            )
        );
    }

    /// <summary>
    /// One crossing to the host thread: queues the work, waits the standard three seconds, and
    /// samples the crossing for the stats route. Every marshaled request doubles as a probe of
    /// host responsiveness - INCLUDING the journal's nested state read, whose hand-rolled copy
    /// of this scaffold was the one crossing the perf route could not see (the audit's B13).
    /// The caller owns disposal, because the dispatch's blocked path keeps waiting on Done
    /// after dismissing the dialog that owned the thread. <paramref name="Queued"/> is false
    /// when the work never reached the host thread's queue at all - a different thing from work
    /// that was queued and did not finish, and the caller must answer them differently.
    /// </summary>
    private readonly record struct HostCrossing(
        bool Answered,
        Task<Exception?> Done,
        bool Queued,
        Exception? Error = null
    );

    /// <summary>The route whose marshaled work is ON the host thread right now - the lane's
    /// current holder - and the tick it took the lane. Written from the host thread, read by
    /// `stats` on a pool thread, hence the volatile and the interlocked ticks.</summary>
    private volatile string? _laneHolder;
    private long _laneHeldSince;

    /// <summary>
    /// The whole of `component?action=add`: read the kind, refuse a name the project already
    /// holds or a form in a host with no MSForms, add the component, name it - taking the add
    /// back out when the name is refused - and tell the change log and the surface.
    ///
    /// It is one operation with one outcome, and it sat inline in the route's switch, which is
    /// how that switch came to nest ten levels deep - the deepest point in this codebase
    /// (measured 2026-08-29). Every refusal below is the same sentence it was inline; the only
    /// thing that changed is where it lives.
    /// </summary>
    /// <returns>The reply to send: the component reply, or a refusal in words.</returns>
    private string AddComponent(
        string? kindText,
        string? componentName,
        string? componentProject,
        string? componentOwner
    )
    {
        // 1 standard, 2 class, 3 form, the VBE's own numbering, and the words for them as well.
        //
        // The words matter because this only parsed an int, and anything else fell through to
        // the default: "kind=class" handed back a STANDARD module and still answered ok, so a
        // caller asking for a class got one that could not hold a Friend member, and the
        // analyzer was right to complain about it. Nothing said no. An unparseable kind is now
        // refused rather than guessed at.
        var kind = (kindText ?? string.Empty)
            .Trim()
            .ToLowerInvariant() switch
        {
            "" => 1,
            "1" or "module" or "standard" => 1,
            "2" or "class" => 2,
            "3" or "form" or "userform" => 3,
            _ => 0
        };

        if (kind == 0)
        {
            return HostError($"kind '{kindText}' is not one of 1/module/standard, 2/class, 3/form");
        }

        var refused = AddComponentCore(
            kind,
            componentName,
            componentProject,
            componentOwner,
            out var finalName,
            seedOptionExplicit: true
        );

        if (refused is not null)
        {
            return HostError(refused);
        }

        return System.Text.Json.JsonSerializer.Serialize(
            new DebugComponentReply(true, finalName, "add"),
            DebugJsonContext.Default.DebugComponentReply
        );
    }

    /// <summary>
    /// Adds one component, in words on refusal and with the settled name on success.
    ///
    /// Split from the route so the restore path can add through the SAME code - the taken-name
    /// check, the MSForms refusal, the change-log recording and the republish - rather than
    /// growing a third way for a module to arrive (the comment at the recording site already
    /// calls two a smell).
    ///
    /// `seedOptionExplicit` is true for a NEW module somebody asked for, where the setting's
    /// promise applies, and false from the restore path: restore recreates what was recorded,
    /// and a module recorded empty comes back empty.
    /// </summary>
    private string? AddComponentCore(
        int kind,
        string? componentName,
        string? componentProject,
        string? componentOwner,
        out string finalName,
        bool seedOptionExplicit = false
    )
    {
        finalName = string.Empty;

        // The api mirrors the UI: Access's VBE has no MSForms, offers no Insert > UserForm, and
        // would fail the Add(3) with a COM mumble. The refusal is designated instead (the
        // owner, 2026-08-19).
        if (kind == 3 && !HostApp.CarriesMsForms)
        {
            return $"{HostApp.Name} VBA has no UserForms, so kind=form cannot be added here";
        }

        using var project = !string.IsNullOrWhiteSpace(componentProject)
            ? FindProjectByDisplayName(componentProject)
            : (!string.IsNullOrWhiteSpace(componentOwner) ? FindProjectByDisplayName(componentOwner) : null)
                ?? _editor.GetObject("ActiveVBProject");

        if (project is null)
        {
            return !string.IsNullOrWhiteSpace(componentProject)
                ? $"no open project named '{componentProject}'"
                : "no active project is available";
        }

        var actualOwner = ProjectReader.Identity(project).Id;

        // A NAME ALREADY TAKEN IS SAID IN WORDS. The editor answers a duplicate with a bare
        // `Unexpected HRESULT`, which names neither the problem nor the module - a caller reads
        // it as the product having broken rather than as a name it can simply change. Measured
        // eighteen times across two chaos walks before anyone worked out the two runs had
        // chosen the same name.
        if (componentName is { Length: > 0 } && FindComponent(componentName, actualOwner, out _) is { } taken)
        {
            taken.Dispose();
            return $"'{componentName}' is already a component of "
                + "this project; choose another name or remove that one first";
        }

        using var components = project.GetObject("VBComponents");
        using var added = components?.CallObject("Add", kind);

        if (added is null)
        {
            return "the project would not add a component";
        }

        // Named here rather than left as Module1, because a fixture is its names. The editor
        // refuses some outright - Circle is owned by the Excel object library - and says so with
        // a bare HRESULT, so the refusal is reported with the name that caused it.
        if (componentName is { Length: > 0 })
        {
            try
            {
                added.SetString("Name", componentName);
            }

            catch (Exception ex)
            {
                // Taken back out. A refused name otherwise leaves a Module1 nobody asked for, in
                // a project a fixture is about to make claims about - and the next run finds it
                // and is confused by it. Add either produces the component that was asked for or
                // produces nothing.
                try
                {
                    using (HoldCodePanes())
                    {
                        components?.InvokeWithObject("Remove", added);
                    }
                }

                catch (Exception undo)
                {
                    Log.Warn($"component: could not undo the add ({undo.GetType().Name})");
                }

                return $"'{componentName}' was refused as a name, so nothing was added ({ex.Message.Trim()})";
            }
        }

        finalName = added.GetString("Name") ?? string.Empty;

        if (seedOptionExplicit)
        {
            // Before the change log records the add, so the module is recorded as it was born.
            SeedOptionExplicit(added);
        }

        Log.Info($"component: added {finalName} (kind {kind})");

        // THE SECOND PLACE A MODULE CAN ARRIVE. The menu's insert has its own implementation of
        // this, and hooking one of the two is how the change log came to record a module being
        // filled with no sign of it arriving (2026-08-22). Both are told now; that there are two
        // is its own smell, and one worth taking out separately rather than in a change about
        // the log.
        RecordChange(
            finalName,
            actualOwner,
            Core.Changes.ChangeKind.Added,
            null,
            ProjectReader.ReadSource(added) ?? string.Empty,
            componentKind: ComponentKind(kind)
        );

        // The strip AND the tree. Neither republishes on its own, and they are separate
        // publishes: the first version of this route refreshed the tabs only, so the explorer
        // went on listing three components while the strip showed eight - a surface describing
        // two different projects at once (the developer, 2026-08-07).
        ComponentsChanged();

        return null;
    }

    /// <summary>
    /// Writes Option Explicit into a component xlide just created, when
    /// editor.insertOptionExplicit asks for it and the editor's own Require Variable
    /// Declaration has not already done so - the two compose: whoever gets there first wins,
    /// and the line appears once. Called before the change log records the add, so the module
    /// is recorded as it was born. Both creation paths call this; restore never does.
    /// </summary>
    private void SeedOptionExplicit(DispatchObject added)
    {
        if (!_settings.InsertOptionExplicit)
        {
            return;
        }

        try
        {
            using var code = added.GetObject("CodeModule");

            if (code is null)
            {
                return;
            }

            // The just-born module's text is the HOST's, not a developer's: empty, or the
            // option lines the editor's own settings put there (Access adds Option Compare
            // Database). A loose Contains is safe against that text in a way it would not be
            // against code somebody wrote.
            var lines = code.GetInt32("CountOfLines");
            var held = lines > 0 ? code.CallToString("Lines", 1, lines) : string.Empty;

            if (held.Contains("Option Explicit", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            code.Invoke("InsertLines", 1, "Option Explicit");
            _hostCaretFollow.CancelFollow();
            RecordHostCaretBaselineFromActivePane();
        }

        catch (Exception ex)
        {
            // A module arriving without its line is a lesser wrong than an add that fails.
            Log.Warn($"component: Option Explicit could not be inserted ({ex.Message.Trim()})");
        }
    }

    private HostCrossing CrossToHost(EditorSurface host, Action work)
    {
        // Already on the host thread - a request through the inside door. Queueing here would
        // be a deadlock wearing a timeout's clothes: the queued work waits for the thread that
        // is standing right here waiting for the queue. Run it now. Not sampled as a marshal,
        // because no marshal happened and a flood of zero-cost samples would flatter the stats.
        if (Environment.CurrentManagedThreadId == _hostThreadId)
        {
            Exception? inlineError = null;

            try
            {
                work();
            }

            catch (Exception ex)
            {
                inlineError = ex;
            }

            return new HostCrossing(true, Task.FromResult(inlineError), Queued: true, Error: inlineError);
        }

        // TaskCompletionSource needs no disposal, so a host callback that finishes after a
        // timeout still completes harmlessly instead of throwing ObjectDisposedException.
        var done = new TaskCompletionSource<Exception?>(TaskCreationOptions.RunContinuationsAsynchronously);
        Exception? marshaledError = null;
        var began = Environment.TickCount64;
        var queued = host.RunOnHostThread(() =>
        {
            try
            {
                work();
            }

            catch (Exception ex)
            {
                marshaledError = ex;
            }

            finally
            {
                done.TrySetResult(marshaledError);
            }
        });

        // WORK THAT WAS NEVER QUEUED IS NOT WORK THAT IS SLOW. Waiting the full budget for an
        // action nobody holds only delays a wrong answer - the caller was told the host thread
        // was busy with VBA when the surface had simply gone (2026-08-29).
        if (!queued)
        {
            return new HostCrossing(false, done.Task, Queued: false);
        }

        var answered = done.Task.Wait(TimeSpan.FromSeconds(3));
        PerfCounters.Marshal(Environment.TickCount64 - began);
        return new HostCrossing(answered, done.Task, Queued: true, Error: answered ? marshaledError : null);
    }

    /// <summary>
    /// Runs a pool-side route's STA host callback with consistent lane tracking, optional
    /// change attribution and raised-dialog tracking, and full error/unqueued/timeout reporting.
    /// Returns null on success or an error reply to return immediately.
    /// </summary>
    private ApiServer.ApiReply? CrossPoolRouteToHost(
        EditorSurface host,
        ApiServer.ApiRequest request,
        Action work,
        bool trackDialogs
    )
    {
        var standingBefore = trackDialogs
            ? DialogWatch
                .Dialogs()
                .Select(row => row.Window)
                .ToHashSet(StringComparer.Ordinal)
            : null;

        if (trackDialogs && request.Query.ContainsKey("keep"))
        {
            System.Threading.Interlocked.Exchange(ref _keepAskedAt, Environment.TickCount64);
        }

        request.Query.TryGetValue("by", out var by);
        var crossing = CrossToHost(host, () =>
        {
            _laneHolder = request.Route;
            System.Threading.Interlocked.Exchange(ref _laneHeldSince, Environment.TickCount64);

            try
            {
                if (trackDialogs || by is { Length: > 0 })
                {
                    AttributedTo(by, () =>
                    {
                        work();
                        return 0;
                    });
                }

                else
                {
                    work();
                }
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
        });

        if (standingBefore is not null)
        {
            RememberRaisedDialogs(standingBefore, keep: request.Query.ContainsKey("keep"));
        }

        if (!crossing.Queued)
        {
            Log.Info($"marshal: '{request.Route}' was not queued - the surface has no overlay");
            return ApiError(
                "the editor surface has no window to run work on, so nothing was run - "
                    + "the session is shutting down or the surface is being rebuilt"
            );
        }

        if (!crossing.Answered)
        {
            if (standingBefore is not null)
            {
                var holderNow = _laneHolder;
                var blocked = AnswerBlockedRequest(
                    standingBefore,
                    crossing.Done,
                    () => null,
                    request.Query.ContainsKey("keep"),
                    out var completed,
                    holderNow,
                    holderNow is null
                        ? 0
                        : Environment.TickCount64 - System.Threading.Interlocked.Read(ref _laneHeldSince)
                );

                if (!completed)
                {
                    return blocked;
                }
            }

            else
            {
                return ApiError("the host thread did not answer in time");
            }
        }

        var hostError = crossing.Error ?? (crossing.Done.IsCompletedSuccessfully ? crossing.Done.Result : null);

        if (hostError is { } error)
        {
            return ApiError($"{error.GetType().Name}: {error.Message}");
        }

        return null;
    }

    /// <summary>
    /// A boolean query argument, read one way.
    ///
    /// THERE WERE TWO RULES IN THIS FILE and they disagreed about the same text. Six sites took
    /// anything that was not the literal "0" as true, so `reset=false` cleared the counters and
    /// `text=no` asked for the text. Two sites wanted an affirmative word, so `live=1` worked and
    /// `live=yes` did not, depending which route you were calling. Both readings are defensible
    /// and a caller cannot hold both, which is what makes it a defect rather than a preference.
    ///
    /// Absent, or a word neither list knows, answers the fallback: a route's default is the
    /// route's business, and a typo must not silently mean the opposite of what it looks like.
    /// </summary>
    private static bool Flag(ApiServer.ApiRequest request, string name, bool fallback = false)
    {
        ArgumentNullException.ThrowIfNull(request);

        if (!request.Query.TryGetValue(name, out var value))
        {
            return fallback;
        }

        return value.ToLowerInvariant() switch
        {
            "1" or "true" or "yes" or "on" => true,
            "0" or "false" or "no" or "off" => false,
            // Present and unreadable. "reset=maybe" is a caller who believes they asked for
            // something, and the honest answer is the route's default rather than a guess.
            _ => fallback
        };
    }

    /// <summary>
    /// The project a request named, or null when it named none.
    ///
    /// A NAMED PROJECT THAT DOES NOT RESOLVE IS AN ERROR, and this is the whole point of the
    /// method. Every route used to write `ProjectIdFromDisplay(asked) ?? _shownProject` or
    /// `FindProjectByDisplayName(asked) ?? ActiveVBProject`, so a value that matched nothing
    /// silently became a different workbook - and with two workbooks each holding a Helpers, the
    /// caller got the wrong module and no indication of it. Naming a workbook and being answered
    /// about another is worse than being refused, because a refusal can be read.
    ///
    /// An ABSENT argument is not an error: "the one on screen" is a reasonable default and most
    /// callers have exactly one workbook open. Only a name that was given and did not land.
    /// </summary>
    private string? ResolveNamedProject(string? asked, out string? complaint)
    {
        complaint = null;

        if (string.IsNullOrEmpty(asked))
        {
            return null;
        }

        if (ProjectIdFromDisplay(asked) is { } resolved)
        {
            return resolved;
        }

        var open = _projectNames.Values
            .Where(name => name.Length > 0)
            .Distinct()
            .ToArray();
        complaint = $"no open workbook answers to '{asked}'"
            + (open.Length > 0 ? $". Open: {string.Join(", ", open)}" : "; none are open")
            + ". A display name, a full path or a project identity all resolve.";

        return null;
    }

    /// <summary>A request's wait budget, clamped to something a stuck page cannot outlast.</summary>
    private static int WaitMilliseconds(ApiServer.ApiRequest request, int fallback)
    {
        ArgumentNullException.ThrowIfNull(request);
        return request.Query.TryGetValue("waitMs", out var text) && int.TryParse(text, out var asked)
            ? Math.Clamp(asked, 100, 120_000)
            : fallback;
    }

    /// <summary>A string as a JavaScript (JSON) literal, quotes included.</summary>
    private static string JsonString(string value) => "\"" + System.Text.Json.JsonEncodedText.Encode(value) + "\"";

    /// <summary>Identifies each pending script, so two callers cannot collect each other's.</summary>
    private static int _pageScriptId;

    /// <summary>
    /// Runs a script in a page and answers with its result as JSON.
    ///
    /// A PROMISE is awaited rather than reported as an empty object, which is what the
    /// browser's own ExecuteScript does with one: every async probe written against this
    /// door returned `{}` and looked like a page fault until the shape was recognised
    /// (2026-08-06). The script is evaluated inside a wrapper that stashes a pending promise
    /// on the page and hands back a ticket; the ticket is collected on a poll until the
    /// promise settles or the budget runs out.
    ///
    /// Only the START of each call crosses to the host thread. The browser delivers its
    /// answer by calling back on that same thread, so THIS thread - a pool thread - is the
    /// one that waits; waiting on the host thread would be waiting for a callback that
    /// cannot arrive until the waiting stops.
    /// </summary>
    private (bool Answered, int ErrorCode, string Result, string? Error) RunPageScript(
        string script,
        string? surface,
        int budgetMs
    )
    {
        var host = _editorSurface;

        if (host is null)
        {
            return (false, 0, string.Empty, "The editor is still starting. Try again in a moment.");
        }

        var ticket = Interlocked.Increment(ref _pageScriptId);
        var wrapper = $$"""
            (function () {
              var script = {{JsonString(script)}};
              var id = {{ticket}};
              window.__xlideEval = window.__xlideEval || {};
              try {
                var value = (0, eval)(script);
                if (value && typeof value.then === "function") {
                  window.__xlideEval[id] = { pending: true };
                  Promise.resolve(value).then(
                    function (settled) { window.__xlideEval[id] = { value: settled === undefined ? null : settled }; },
                    function (failed) { window.__xlideEval[id] = { error: String((failed && failed.message) || failed) }; });
                  return JSON.stringify({ pending: id });
                }
                return JSON.stringify({ value: value === undefined ? null : value });
              } catch (error) {
                return JSON.stringify({ error: String((error && error.message) || error) });
              }
            })()
            """;

        var first = RunPageScriptOnce(wrapper, surface, Math.Min(budgetMs, 10_000));

        if (first.Error is not null || !first.Answered)
        {
            return first;
        }

        var opened = ReadWrapped(first.Result);

        if (!opened.Pending)
        {
            return (first.Answered, first.ErrorCode, opened.Payload, null);
        }

        // A promise: collect the ticket until it settles. The page keeps running between
        // polls, which is the whole point - this thread is not holding anything it needs.
        var deadline = Environment.TickCount64 + budgetMs;
        var collector = $$"""
            (function () {
              var id = {{ticket}};
              var held = (window.__xlideEval || {})[id];
              if (!held) { return JSON.stringify({ error: "the pending result was lost" }); }
              if (held.pending) { return JSON.stringify({ pending: id }); }
              delete window.__xlideEval[id];
              return JSON.stringify(held);
            })()
            """;

        /*
         * The wait BACKS OFF rather than sitting at 40ms.
         *
         * A flat 40ms before the first poll put a floor of about 70ms under every promise this
         * door returns - the initial call, the sleep, and the poll, each of the last two a page
         * round trip. Most of what comes back is a hover or a completion that settled in single
         * digits and then waited four times as long to be collected.
         *
         * It showed up as a scaling curve that would not move: hover measured 77ms on a
         * 109-line module and 77ms on an 11,000-line one, while the analyzer's own share went
         * from 1ms to 9ms (2026-08-08). The door was the whole measurement.
         *
         * Starting at 2ms and doubling to 40ms keeps a fast answer fast without spinning on a
         * slow one: a 200ms analysis is polled about a dozen times rather than five, which costs
         * nothing anybody can measure.
         */
        var pause = 2;

        while (Environment.TickCount64 < deadline)
        {
            Thread.Sleep(pause);
            pause = Math.Min(40, pause * 2);

            var poll = RunPageScriptOnce(collector, surface, 3000);

            if (poll.Error is not null)
            {
                return poll;
            }

            if (!poll.Answered)
            {
                continue;
            }

            var settled = ReadWrapped(poll.Result);

            if (!settled.Pending)
            {
                return (poll.Answered, poll.ErrorCode, settled.Payload, null);
            }
        }

        return (false, 0, string.Empty, $"the script did not settle within {budgetMs}ms");
    }

    /// <summary>Unwraps one wrapper answer: its payload, and whether it is still a ticket.</summary>
    private static (bool Pending, string Payload) ReadWrapped(string answer)
    {
        try
        {
            // The wrapper returns a STRING, so the browser's answer is that string as JSON.
            using var outer = System.Text.Json.JsonDocument.Parse(answer);
            var inner = outer.RootElement.ValueKind == System.Text.Json.JsonValueKind.String
                ? outer.RootElement.GetString() ?? "{}"
                : answer;

            using var parsed = System.Text.Json.JsonDocument.Parse(inner);

            if (parsed.RootElement.TryGetProperty("pending", out _))
            {
                return (true, string.Empty);
            }

            if (parsed.RootElement.TryGetProperty("error", out var error))
            {
                return (false, HostError(error.GetString() ?? "the script failed"));
            }

            return (false, parsed.RootElement.TryGetProperty("value", out var value) ? value.GetRawText() : "null");
        }

        catch (Exception)
        {
            // An answer that is not the wrapper's shape is passed through as it came: a
            // caller reading a raw result is better served than one told nothing.
            return (false, answer);
        }
    }

    /// <summary>One ExecuteScript round trip, with the host-thread hop and its deadlines.</summary>
    private (bool Answered, int ErrorCode, string Result, string? Error) RunPageScriptOnce(
        string script,
        string? surface,
        int budgetMs
    )
    {
        var host = _editorSurface;

        if (host is null)
        {
            return (false, 0, string.Empty, "The editor is still starting. Try again in a moment.");
        }

        // From the host thread itself this can only ever time out: ExecuteScript's answer is
        // delivered by the pump, and the pump is what this wait would be blocking. That was
        // already true for doctor's page probe when it runs on-host - it burned its three-second
        // scheduling wait and reported nothing - and it is true for every inside-door call.
        // Saying so at once beats proving it slowly.
        if (Environment.CurrentManagedThreadId == _hostThreadId)
        {
            return (
                false,
                0,
                string.Empty,
                "a page script cannot be awaited from the host thread itself: its answer arrives "
                    + "by the pump this wait would block. Page routes answer at the HTTP door."
            );
        }

        var scheduled = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var scriptDone = new TaskCompletionSource
            < (int ErrorCode, string Result)
            > (TaskCreationOptions.RunContinuationsAsynchronously);

        if (!host.RunOnHostThread(() =>
            {
                var started = false;

                try
                {
                    var browser = surface == "palette" ? _browserPalette?.Browser : _editorSurface?.Browser;
                    started = browser is not null && browser.ExecuteScript(script, (code, json) =>
                        {
                            scriptDone.TrySetResult((code, json ?? string.Empty));
                        });
                }

                finally
                {
                    scheduled.TrySetResult(started);
                }
            }))
        {
            return (false, 0, string.Empty, "the host thread did not start the script in time");
        }

        if (!scheduled.Task.Wait(TimeSpan.FromSeconds(3)))
        {
            return (false, 0, string.Empty, "the host thread did not start the script in time");
        }

        if (!scheduled.Task.Result)
        {
            return (false, 0, string.Empty, "that surface has no page to run script in");
        }

        if (!scriptDone.Task.Wait(budgetMs))
        {
            return (false, 0, string.Empty, null);
        }

        var (errorCode, result) = scriptDone.Task.Result;
        return (true, errorCode, result, null);
    }

    /// <summary>
    /// ASKS the page what it recorded going wrong. The fallback behind the pushed report.
    ///
    /// The FIRST rather than the last: a bundle that dies on load throws once and then produces a
    /// cascade of consequences, and the consequences are the part that is easy to find.
    ///
    /// This can be asked of a page that never booted, which is the whole reason it exists - a
    /// module throwing during initialisation leaves the JavaScript context perfectly alive, so the
    /// ring boot.js installed before it is still there to be read.
    /// </summary>
    private (string? Error, bool Asked) AskPageForItsError()
    {
        /*
         * A SECOND, well inside the deadline of the route that calls it.
         *
         * The first version asked for three, which is the whole budget a host-thread route gets,
         * so doctor stopped answering at all in the one state this was added for: the page dead,
         * the finding ready, and the route timing out before it could say so. Measured immediately
         * after adding it, against a bundle broken on purpose (2026-08-09). A diagnostic that
         * spends the caller's entire budget is not a diagnostic.
         */
        var read = RunPageScript(
            """
            (function () {
              var ring = window.__xlideConsole;
              if (!ring) { return null; }
              for (var i = 0; i < ring.length; i++) {
                if (ring[i].indexOf("UNCAUGHT") === 0 || ring[i].indexOf("UNHANDLED REJECTION") === 0) {
                  return ring[i];
                }
              }
              return null;
            })()
            """,
            null,
            1000
        );

        // "The page recorded nothing" and "the page could not be asked" are opposite answers, and
        // reporting the second as the first would say a broken page is probably still starting.
        if (!read.Answered || read.Error is not null)
        {
            return (null, false);
        }

        if (string.IsNullOrWhiteSpace(read.Result) || read.Result == "null")
        {
            return (null, true);
        }

        // The page answers as JSON, so a string comes back quoted. Unwrapped with JsonDocument
        // rather than a generic Deserialize: this library is published ahead-of-time and the
        // reflecting overloads are refused outright there.
        var line = read.Result.Trim();

        if (line.StartsWith('"'))
        {
            try
            {
                using var parsed = System.Text.Json.JsonDocument.Parse(line);
                line = parsed.RootElement.GetString() ?? line;
            }

            catch (System.Text.Json.JsonException)
            {
                // Left as it came. A finding that says something odd beats no finding.
            }
        }

        // One line, trimmed: a stack can be a dozen frames and a finding is meant to be read.

        var firstLine = line
            .Split('\n')[0]
            .Trim();
        return (firstLine.Length > 300 ? firstLine[..300] + "..." : firstLine, true);
    }

    /// <summary>
    /// A FALLBACK. The page installs this ring itself, in boot.js, ahead of its own bundle.
    ///
    /// This ran at page-ready and was the only installer, which made the ring useless for the
    /// failure it most needed to cover: a bundle that throws while its modules initialise never
    /// reaches ready, so the ring was never created and the `console` route answered
    /// `{"installed": false, "lines": []}` at exactly the moment somebody was asking why the page
    /// was blank (2026-08-09). Ownership moved into the page, where nothing can run before it.
    ///
    /// Kept because a page served from somewhere without boot.js - an older bundle, a hand-built
    /// dist - should still say something rather than nothing. It no-ops when boot.js has run,
    /// which it detects through the same flag boot.js sets.
    ///
    /// The console is WRAPPED rather than replaced: everything still reaches DevTools when a
    /// client is attached.
    /// </summary>
    private void InstallConsoleRing()
    {
        const string install = """
            (function () {
              if (window.__xlideConsoleInstalled) { return "already"; }
              window.__xlideConsoleInstalled = true;
              window.__xlideConsole = [];

              ["log", "info", "warn", "error", "debug"].forEach(function (level) {
                var original = console[level];
                console[level] = function () {
                  try {
                    var parts = [];
                    for (var i = 0; i < arguments.length; i++) {
                      var one = arguments[i];
                      parts.push(typeof one === "string" ? one
                        : (one && one.message) ? String(one.message)
                        : (function () { try { return JSON.stringify(one); } catch (e) { return String(one); } })());
                    }
                    window.__xlideConsole.push(level + ": " + parts.join(" "));
                    if (window.__xlideConsole.length > 500) { window.__xlideConsole.shift(); }
                  } catch (ignored) { }
                  return original.apply(console, arguments);
                };
              });

              return "installed";
            })()
            """;

        // Fire and forget on a pool thread: this runs from the ready handler, which is ON
        // the host thread, and the script's answer arrives on that same thread - waiting
        // here would wait for a callback that cannot arrive until the waiting stops.
        _ = Task.Run(() => RunPageScriptOnce(install, null, 4000));
    }

    /// <summary>
    /// Where a surface's page sits inside the captured frame, in the frame's own pixels.
    ///
    /// A page reports coordinates relative to its own client area and cannot see where that
    /// area is; a frame capture is the whole window. The difference between the two window
    /// rectangles is what turns one into the other.
    /// </summary>
    private (int X, int Y) SurfaceOriginInFrame(string? which)
    {
        var surfaceWindow = which == "palette" ? _browserPalette?.Handle ?? 0 : _editorSurface?.SurfaceWindow ?? 0;

        if (surfaceWindow == 0 || _frame == 0)
        {
            return (0, 0);
        }

        // The palette is captured as its own window, so its page starts at its own origin.
        if (which == "palette")
        {
            return (0, 0);
        }

        unsafe
        {
            Interop.Rect surfaceRect;
            Interop.Rect frameRect;

            if (
                !Interop.Win32.GetWindowRect(surfaceWindow, &surfaceRect)
                || !Interop.Win32.GetWindowRect(_frame, &frameRect)
            )
            {
                return (0, 0);
            }

            return (surfaceRect.Left - frameRect.Left, surfaceRect.Top - frameRect.Top);
        }
    }

    /// <summary>When the page bundle beside the running shim was built, or "(unknown)".</summary>
    private static string BundleBuiltUtc()
    {
        var directory = Interop.ShimModule.SharedDirectory;
        var bundle = directory is null ? null : Path.Combine(directory, "ui", "editor", "dist", "editor.js");
        return bundle is not null && File.Exists(bundle)
            ? File
                .GetLastWriteTimeUtc(bundle)
                .ToString("s", System.Globalization.CultureInfo.InvariantCulture)
            : "(unknown)";
    }

    /// <summary>
    /// Whether the page is running a bundle older than the one on disk - the question behind
    /// "why is my fix not in the page", which cost three rounds of confusion in one day. The
    /// page stamps itself to the second at build time; a stamp before the file's own write
    /// time by more than a minute means the browser is serving something cached.
    /// </summary>
    private static bool StampIsBehind(string pageStamp, string bundleStamp) =>
        DateTime.TryParse(
            pageStamp,
            System.Globalization.CultureInfo.InvariantCulture,
            System.Globalization.DateTimeStyles.None,
            out var page
        )
            && DateTime.TryParse(
                bundleStamp,
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None,
                out var bundle
            )
            && bundle - page > TimeSpan.FromMinutes(1);

    /// <summary>
    /// The whole visible arrangement, read from the page: the four dock sections with their
    /// group trees, the editor groups with what each shows, and the sizes. One answer in
    /// place of the dozen ad-hoc measurements this layout's development needed.
    /// </summary>
    private const string LayoutScript = """
        (function () {
          var round = function (n) { return Math.round(n); };
          var boxOf = function (el) {
            var b = el.getBoundingClientRect();
            return { x: round(b.x), y: round(b.y), w: round(b.width), h: round(b.height) };
          };

          var sections = ["left", "right", "top", "bottom"].map(function (side) {
            var dock = document.getElementById("dock-" + side);
            if (!dock || dock.hidden) { return { side: side, standing: false, groups: [] }; }
            var groups = [].slice.call(dock.querySelectorAll(".dock-group")).map(function (group) {
              return {
                tabs: [].slice.call(group.querySelectorAll(".panel-tab")).map(function (tab) {
                  return { pane: tab.dataset.panel, active: tab.classList.contains("active") };
                }),
                box: boxOf(group)
              };
            });
            return { side: side, standing: true, box: boxOf(dock), groups: groups };
          });

          var workspace = window.xlideBridge && window.xlideBridge.workspace;
          var editors = [];
          if (workspace) {
            editors = [].slice.call(document.querySelectorAll(".editor-group")).map(function (group) {
              return {
                tabs: [].slice.call(group.querySelectorAll(".tab")).map(function (tab) {
                  return {
                    module: tab.dataset.module,
                    project: tab.dataset.project || null,
                    active: tab.classList.contains("active"),
                    dirty: tab.classList.contains("dirty")
                  };
                }),
                activeGroup: group.classList.contains("active-group"),
                box: boxOf(group)
              };
            });
          }

          var area = document.getElementById("editor-area");
          var empty = document.getElementById("empty-view");

          // An OBJECT, not a string: the runner already carries the value across as JSON,
          // and stringifying here would deliver the whole answer as one quoted string that
          // every caller then has to unescape.
          return {
            sections: sections,
            editorGroups: editors,
            editorArea: area ? boxOf(area) : null,
            emptyWorkspace: !!(empty && !empty.hidden),
            documents: workspace ? window.xlideBridge.documents.all() : [],
            dragging: !!document.querySelector(".drag-dim")
          };
        })()
        """;

    /// <summary>
    /// Answers one debug-door request. Arrives on a pool thread. Routes that read files,
    /// ring buffers, or the reader thread's published snapshots answer right here; routes
    /// that read the session or drive the editor cross to the host thread and wait with a
    /// deadline. The immediate route runs the line on the host thread and waits for its
    /// result HERE, on the door's thread, so a Compile-error box it raises does not jam the
    /// wait; the one thing no deadline outlasts is a line that stops at a real breakpoint,
    /// which is the debugger working.
    /// </summary>
}
