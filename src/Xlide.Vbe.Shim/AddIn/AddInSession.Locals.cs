using System.Text.RegularExpressions;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;

namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// Expands the native Locals tree and fills the one gap its accessibility provider leaves:
/// VBE paints user-class fields and properties but omits those rows from UI Automation.
/// Only a user click asks for class values; the native reader remains the source for everything
/// else. Public fields and no-argument getters are the members that can be evaluated safely by
/// name in the paused frame.
/// </summary>
internal sealed partial class AddInSession
{
    private readonly record struct LocalKey(string? Context, string Expression, int Depth);

    private readonly record struct WatchKey(int RootOrdinal, string Context, string Expression, int Depth);

    private readonly record struct ClassMember(string Name, string Kind);

    private readonly object _classLocalLock = new();
    private readonly Dictionary<LocalKey, SurfaceLocalRow[]> _classLocalRows = [];
    private readonly Dictionary<LocalKey, int> _classLocalTokens = [];
    private readonly Dictionary<LocalKey, string> _classLocalReceivers = [];
    private readonly Dictionary<WatchKey, SurfaceWatchRow[]> _classWatchRows = [];
    private readonly Dictionary<WatchKey, int> _classWatchTokens = [];
    private readonly Dictionary<WatchKey, string> _classWatchReceivers = [];
    private int _classLocalSerial;
    private int _classLocalEpoch;

    private static bool IsSafeClassReceiverExpression(string expression)
    {
        if (string.IsNullOrWhiteSpace(expression) || expression.Length > 140)
        {
            return false;
        }

        return Regex.IsMatch(
            expression,
            @"^[\p{L}_][\p{L}\p{N}_]*(?:\(\s*[+-]?\d+(?:\s*,\s*[+-]?\d+)*\s*\))*(?:\.[\p{L}_][\p{L}\p{N}_]*(?:\(\s*[+-]?\d+(?:\s*,\s*[+-]?\d+)*\s*\))*)*$",
            RegexOptions.CultureInvariant
        );
    }

    internal static string QualifyTreeExpression(
        int targetIndex,
        int count,
        Func<int, (string Expression, int Depth)> getRow
    )
    {
        if (targetIndex < 0 || targetIndex >= count)
        {
            return string.Empty;
        }

        var path = new List<string>(4);

        for (var i = 0; i <= targetIndex; i++)
        {
            var (expr, depth) = getRow(i);
            var clampedDepth = Math.Max(0, depth);

            if (path.Count > clampedDepth)
            {
                path.RemoveRange(clampedDepth, path.Count - clampedDepth);
            }

            while (path.Count < clampedDepth)
            {
                path.Add(string.Empty);
            }

            path.Add(expr.Trim());
        }

        path.RemoveAll(string.IsNullOrEmpty);

        if (path.Count == 0)
        {
            return string.Empty;
        }

        var qualified = path[0];
        var prevSegment = qualified;

        for (var i = 1; i < path.Count; i++)
        {
            var seg = path[i];
            var paren = prevSegment.IndexOf('(');
            var prevBase = (paren > 0 ? prevSegment[..paren] : prevSegment).Trim();

            if (seg.StartsWith(qualified + "(", StringComparison.OrdinalIgnoreCase))
            {
                qualified = seg;
            }

            else if (
                prevBase.Length > 0
                && seg.StartsWith(prevBase + "(", StringComparison.OrdinalIgnoreCase)
                && qualified.EndsWith(prevSegment, StringComparison.OrdinalIgnoreCase)
            )
            {
                qualified = qualified[..^prevSegment.Length] + seg;
            }

            else if (seg.StartsWith('('))
            {
                qualified += seg;
            }

            else if (Regex.IsMatch(seg, @"^[\p{L}_][\p{L}\p{N}_]*$", RegexOptions.CultureInvariant))
            {
                qualified += "." + seg;
            }

            else
            {
                qualified = seg;
            }

            prevSegment = seg;
        }

        return qualified;
    }

    private static bool ReceiversMatch(string candidateReceiver, string editedParent, string? pausedModule)
    {
        if (string.Equals(candidateReceiver, editedParent, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        if (!string.IsNullOrWhiteSpace(pausedModule))
        {
            var prefix = pausedModule.Trim() + ".";

            if (string.Equals(prefix + candidateReceiver, editedParent, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (string.Equals(candidateReceiver, prefix + editedParent, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private string? EffectiveLocalsContext(LocalsReader.LocalsSnapshot? snapshot, bool allowWhenSnapshotEmpty = false)
    {
        if (snapshot?.Context is { Length: > 0 } nativeContext)
        {
            return nativeContext;
        }

        if (!_inBreak || _callStackFrames.Count == 0)
        {
            return null;
        }

        if (
            !allowWhenSnapshotEmpty
            && (snapshot is null || snapshot.Rows.Count == 0 || IsStaleFrameLocalsSnapshot(snapshot))
        )
        {
            return null;
        }

        var idx = Math.Clamp(_breakStop.ViewingFrameIndex, 0, _callStackFrames.Count - 1);
        var frame = _callStackFrames[idx];
        var parts = new List<string>(3);

        if (!string.IsNullOrWhiteSpace(frame.Project)) parts.Add(frame.Project.Trim());

        if (!string.IsNullOrWhiteSpace(frame.Module)) parts.Add(frame.Module.Trim());

        if (!string.IsNullOrWhiteSpace(frame.Procedure)) parts.Add(frame.Procedure.Trim());

        return parts.Count > 0 ? string.Join('.', parts) : (string.IsNullOrWhiteSpace(frame.Raw) ? null : frame.Raw);
    }

    /// <summary>
    /// Detects when the background Locals UIA snapshot still holds rows from the previous
    /// call-stack module right after a cross-module Step Into / frame switch: row 0 in VBE7's
    /// Locals window is either the standard-module container row (<c>Module</c> with empty Value
    /// and Type) or the class/document <c>Me</c> row (<c>ClassName/ClassName</c>), so when its
    /// owner differs from the active call-stack frame's module we wait for the fresh ghost read
    /// rather than stamping the new procedure context onto the old module's rows.
    /// </summary>
    private bool IsStaleFrameLocalsSnapshot(LocalsReader.LocalsSnapshot snapshot)
    {
        if (snapshot.Context is { Length: > 0 } || snapshot.Rows.Count == 0 || !_inBreak || _callStackFrames.Count == 0)
        {
            return false;
        }

        var idx = Math.Clamp(_breakStop.ViewingFrameIndex, 0, _callStackFrames.Count - 1);
        var activeModule = _callStackFrames[idx].Module?.Trim();

        if (string.IsNullOrEmpty(activeModule))
        {
            return false;
        }

        var first = snapshot.Rows[0];

        if (first.Depth != 0 || !string.IsNullOrEmpty(first.Value))
        {
            return false;
        }

        var expr = first.Expression.Trim();

        if (expr.Length == 0 || expr.StartsWith('<'))
        {
            return false;
        }

        if (string.IsNullOrWhiteSpace(first.Type))
        {
            return !string.Equals(expr, activeModule, StringComparison.OrdinalIgnoreCase);
        }

        var slash = first.Type.IndexOf('/');

        if (slash <= 0 || slash != first.Type.LastIndexOf('/'))
        {
            return false;
        }

        var left = first.Type[..slash].Trim();
        var right = first.Type[(slash + 1)..].Trim();

        if (left.Length == 0 || !string.Equals(left, right, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        if (
            !string.Equals(expr, left, StringComparison.OrdinalIgnoreCase)
            && !string.Equals(expr, "Me", StringComparison.OrdinalIgnoreCase)
        )
        {
            return false;
        }

        return !string.Equals(left, activeModule, StringComparison.OrdinalIgnoreCase);
    }

    private void ToggleLocalFromPanel(int index, string expression, int depth, string? context)
    {
        var snapshot = _ghostReaders?.Locals;
        var effectiveContext = EffectiveLocalsContext(snapshot);

        if (
            snapshot is null
                || !string.Equals(effectiveContext ?? string.Empty, context ?? string.Empty, StringComparison.Ordinal)
        )
        {
            return;
        }

        var resolvedIndex = LocalsNestingResolver.ResolveShiftedRowIndex(
            index,
            snapshot.Rows.Count,
            idx => (snapshot.Rows[idx].Expression, snapshot.Rows[idx].Depth),
            expression,
            depth
        );

        if (resolvedIndex < 0)
        {
            return;
        }

        index = resolvedIndex;

        var key = new LocalKey(effectiveContext, expression, depth);
        bool collapsed;

        lock (_classLocalLock)
        {
            collapsed = _classLocalRows.Remove(key);

            if (collapsed)
            {
                _classLocalTokens.Remove(key);
                _classLocalReceivers.Remove(key);
            }
        }

        if (collapsed)
        {
            PublishLocals(stopped: true);
            return;
        }

        var nativeRow = snapshot.Rows[index];
        var receiver = QualifyTreeExpression(
            index,
            snapshot.Rows.Count,
            i => (snapshot.Rows[i].Expression, snapshot.Rows[i].Depth)
        );
        var members = _inBreak
            && !nativeRow.Expanded
            && nativeRow.Value.Length == 0
            && IsSafeClassReceiverExpression(receiver)
            ? PublicClassMembers(nativeRow.Type)
            : [];

        if (members.Length == 0)
        {
            _ghostReaders?.ToggleLocal(index, expression, depth, snapshot.Context);
            return;
        }

        // User-class member reads require evaluating in the native Immediate window; do not
        // hijack the window while the developer has it popped out or switched to native VBE (#551).
        if (SyncNativeImmediateState() || _nativeVbeMode)
        {
            lock (_classLocalLock)
            {
                _classLocalTokens[key] = ++_classLocalSerial;
                _classLocalReceivers[key] = receiver;
                _classLocalRows[key] = [new SurfaceLocalRow("Members", "<unavailable>", "", depth + 1)];
            }

            PublishLocals(stopped: true);
            return;
        }

        var epoch = _classLocalEpoch;
        int token;

        lock (_classLocalLock)
        {
            token = ++_classLocalSerial;
            _classLocalTokens[key] = token;
            _classLocalReceivers[key] = receiver;
            _classLocalRows[key] = [new SurfaceLocalRow("Loading members…", "", "", depth + 1)];
        }

        PublishLocals(stopped: true);

        _ = Task.Run(
            () =>
            {
                var rows = new List<SurfaceLocalRow>(members.Length);
                var started = Environment.TickCount64;
                Interlocked.Increment(ref _silentImmediateReads);

                try
                {
                    foreach (var member in members)
                    {
                        lock (_classLocalLock)
                        {
                            if (
                                _classLocalEpoch != epoch
                                || !_classLocalTokens.TryGetValue(key, out var current)
                                || current != token
                            ) return;
                        }

                        if (Environment.TickCount64 - started > 15_000)
                        {
                            rows.Add(new SurfaceLocalRow("More members", "Not read (time limit)", "", depth + 1));
                            break;
                        }

                        var answer = EvaluateImmediateAway($"? {receiver}.{member.Name}", ImmediateCaller.Locals, 3000);
                        var value = answer.Ran && !answer.Failed
                            ? FormatClassMemberValue(answer.Text, member.Kind)
                            : "<unavailable>";
                        rows.Add(new SurfaceLocalRow(member.Name, value, member.Kind, depth + 1));
                    }
                }

                catch
                {
                    rows.Add(new SurfaceLocalRow("Members", "<unavailable>", "", depth + 1));
                }

                finally
                {
                    // The native Immediate reader is asynchronous. Give it one poll to consume the
                    // just-evaluated output before ordinary panel output is shown again.
                    Thread.Sleep(500);
                    Interlocked.Decrement(ref _silentImmediateReads);
                }

                _editorSurface?.RunOnHostThread(() =>
                {
                    if (!_inBreak || _classLocalEpoch != epoch) return;

                    lock (_classLocalLock)
                    {
                        if (!_classLocalTokens.TryGetValue(key, out var current) || current != token) return;

                        _classLocalRows[key] = [.. rows];
                    }

                    PublishLocals(stopped: true);
                });
            }
        );
    }

    private static string FormatClassMemberValue(string text, string kind)
    {
        var trimmedKind = kind.Trim();

        if (
            string.Equals(trimmedKind, "String", StringComparison.OrdinalIgnoreCase)
            || trimmedKind.EndsWith(".String", StringComparison.OrdinalIgnoreCase)
        )
        {
            return $"\"{text}\"";
        }

        return text;
    }

    private ClassMember[] PublicClassMembers(string kind)
    {
        var names = kind.Split('/');

        if (names.Length != 2) return [];

        var members = new List<ClassMember>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var preferredProject = _breakStop.TrueStop?.ProjectId ?? _shownProject;

        // The first half is the declared interface; querying members found only on the
        // runtime class would fail to compile for an interface-typed local.
        foreach (var className in names.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            var component = FindComponent(className, preferredProject, out _);

            if (component is null && preferredProject is not null)
            {
                component = FindComponent(className, null, out _);
            }

            using (component)
            {
                if (component is null || component.GetInt32("Type") != ClassModuleType) continue;

                var source = ProjectReader.ReadSource(component) ?? string.Empty;

                foreach (Match match in Regex.Matches(
                    source,
                    @"(?im)^\s*(?:Public\s+)?Property\s+Get\s+([\p{L}_][\p{L}\p{N}_]*)\s*\(\s*\)\s*(?:As\s+([\p{L}_][\p{L}\p{N}_.]*))?"
                ))
                {
                    if (seen.Add(match.Groups[1].Value))
                        members.Add(
                            new ClassMember(
                                match.Groups[1].Value,
                                match.Groups[2].Success ? match.Groups[2].Value : "Variant"
                            )
                        );
                }

                foreach (Match match in Regex.Matches(
                    source,
                    @"(?im)^\s*Public\s+([\p{L}_][\p{L}\p{N}_]*)\s+As\s+([\p{L}_][\p{L}\p{N}_.]*)"
                ))
                {
                    if (seen.Add(match.Groups[1].Value))
                        members.Add(new ClassMember(match.Groups[1].Value, match.Groups[2].Value));
                }

                break;
            }
        }

        // An object model can expose hundreds of getters, some expensive or stateful. Keep an
        // explicit click bounded while still covering ordinary user-defined classes.
        return [.. members.Take(24)];
    }

    private SurfaceLocalRow[] SurfaceLocals(LocalsReader.LocalsSnapshot snapshot, string? context)
    {
        var rows = new List<SurfaceLocalRow>(snapshot.Rows.Count);

        lock (_classLocalLock)
        {
            for (var i = 0; i < snapshot.Rows.Count; i++)
            {
                var native = snapshot.Rows[i];
                var key = new LocalKey(context, native.Expression, native.Depth);
                var expanded = _classLocalRows.TryGetValue(key, out var members);
                rows.Add(
                    new SurfaceLocalRow(
                        native.Expression,
                        native.Value,
                        native.Type,
                        native.Depth,
                        native.Expandable,
                        expanded || native.Expanded,
                        i
                    )
                );

                if (expanded) rows.AddRange(members!);
            }
        }

        return [.. rows];
    }

    /// <summary>
    /// Updates a variable's value in the paused Break Mode frame from the Locals pane (#549).
    /// Runs off the host thread like <see cref="ToggleLocalFromPanel"/> so Immediate evaluation
    /// marshals cleanly, refreshes expanded class members and ghost readings, and reports errors
    /// back to the UI without modifying the variable on failure.
    /// </summary>
    private void SetLocalValueFromPanel(int requestId, string expression, string value)
    {
        var trimmedExpression = expression.Trim();
        var trimmedValue = value.Trim();

        if (trimmedExpression.Length == 0 || trimmedValue.Length == 0)
        {
            _editorSurface?.ShowSetLocalValueResult(requestId, ok: false, "Enter a value.");
            return;
        }

        if (trimmedExpression.Any(char.IsControl) || trimmedValue.Any(char.IsControl))
        {
            _editorSurface?.ShowSetLocalValueResult(
                requestId,
                ok: false,
                "Single-line values only (control characters are not allowed)."
            );
            return;
        }

        if (!_inBreak || EffectiveProjectMode() != BreakMode)
        {
            _editorSurface?.ShowSetLocalValueResult(
                requestId,
                ok: false,
                "Pause execution before editing variable values."
            );
            return;
        }

        if (SyncNativeImmediateState() || _nativeVbeMode)
        {
            _editorSurface?.ShowSetLocalValueResult(requestId, ok: false, NativeImmediateOpenRefusal);
            return;
        }

        var epoch = _classLocalEpoch;
        var statement = $"{trimmedExpression} = {trimmedValue}";

        _ = Task.Run(
            () =>
            {
                Interlocked.Increment(ref _silentImmediateReads);

                try
                {
                    var answer = EvaluateImmediateAway(statement, ImmediateCaller.Locals, 4000);

                    if (!answer.Ran)
                    {
                        var reason = string.IsNullOrWhiteSpace(answer.Text)
                            ? "The host did not respond to the assignment."
                            : answer.Text;
                        _editorSurface?.RunOnHostThread(
                            () => _editorSurface?.ShowSetLocalValueResult(requestId, ok: false, reason)
                        );
                        return;
                    }

                    if (answer.Failed)
                    {
                        var reason = string.IsNullOrWhiteSpace(answer.Text)
                            ? "Could not assign that value."
                            : answer.Text;
                        _editorSurface?.RunOnHostThread(
                            () => _editorSurface?.ShowSetLocalValueResult(requestId, ok: false, reason)
                        );
                        return;
                    }

                    // If the edited expression is a member of an expanded user-class local
                    // (e.g. "obj.Count"), re-query its value so the expanded row updates in place
                    // without collapsing the object.
                    RefreshExpandedClassMember(trimmedExpression, epoch);

                    // Wait for the ghost reader thread to capture the post-assignment Locals and
                    // Watches snapshot (bounded to 2.8s so 250+ expanded rows finish refreshing
                    // without flashing stale pre-edit values when the inline input closes, #639).
                    var readers = _ghostReaders;

                    if (readers is not null)
                    {
                        readers.Resume();
                        var targetSeq = readers.RequestInvalidatedRead();
                        var deadline = Environment.TickCount64 + 2800;

                        while (
                            !_stopped
                            && _inBreak
                            && Environment.TickCount64 < deadline
                            && !readers.IsRequestCompleted(targetSeq)
                        )
                        {
                            Thread.Sleep(15);
                        }
                    }

                    _editorSurface?.RunOnHostThread(() =>
                    {
                        if (_inBreak)
                        {
                            ClearBreakHoverCache();
                            PublishLocals(stopped: true);
                            PublishWatches(stopped: true);
                        }

                        _editorSurface?.ShowSetLocalValueResult(requestId, ok: true);
                    });
                }

                catch (Exception ex)
                {
                    var reason = ex.Message;
                    _editorSurface?.RunOnHostThread(
                        () => _editorSurface?.ShowSetLocalValueResult(requestId, ok: false, reason)
                    );
                }

                finally
                {
                    Thread.Sleep(350);
                    Interlocked.Decrement(ref _silentImmediateReads);
                }
            }
        );
    }

    private void RefreshExpandedClassMember(string expression, int epoch)
    {
        var dot = expression.LastIndexOf('.');

        if (dot <= 0 || dot >= expression.Length - 1)
        {
            return;
        }

        var parentExpr = expression[..dot].Trim();
        var memberName = expression[(dot + 1)..].Trim();
        var pausedModule = _breakStop.TrueStop?.Module;
        var matchingLocalKeys = new List<(LocalKey Key, int Index)>();
        var matchingWatchKeys = new List<(WatchKey Key, int Index)>();

        lock (_classLocalLock)
        {
            if (_classLocalEpoch != epoch)
            {
                return;
            }

            foreach (var (key, rows) in _classLocalRows)
            {
                var receiver = _classLocalReceivers.TryGetValue(key, out var rec) ? rec : key.Expression;

                if (!ReceiversMatch(receiver, parentExpr, pausedModule))
                {
                    continue;
                }

                for (var i = 0; i < rows.Length; i++)
                {
                    if (string.Equals(rows[i].Expression, memberName, StringComparison.OrdinalIgnoreCase))
                    {
                        matchingLocalKeys.Add((key, i));
                    }
                }
            }

            foreach (var (key, rows) in _classWatchRows)
            {
                var receiver = _classWatchReceivers.TryGetValue(key, out var rec) ? rec : key.Expression;

                if (!ReceiversMatch(receiver, parentExpr, pausedModule))
                {
                    continue;
                }

                for (var i = 0; i < rows.Length; i++)
                {
                    if (string.Equals(rows[i].Expression, memberName, StringComparison.OrdinalIgnoreCase))
                    {
                        matchingWatchKeys.Add((key, i));
                    }
                }
            }
        }

        if (matchingLocalKeys.Count == 0 && matchingWatchKeys.Count == 0)
        {
            return;
        }

        var answer = EvaluateImmediateAway($"? {expression}", ImmediateCaller.Locals, 2000);

        if (!answer.Ran || answer.Failed)
        {
            return;
        }

        lock (_classLocalLock)
        {
            if (_classLocalEpoch != epoch)
            {
                return;
            }

            foreach (var (key, index) in matchingLocalKeys)
            {
                if (_classLocalRows.TryGetValue(key, out var rows) && index < rows.Length)
                {
                    rows[index] = rows[index] with { Value = FormatClassMemberValue(answer.Text, rows[index].Kind) };
                }
            }

            foreach (var (key, index) in matchingWatchKeys)
            {
                if (_classWatchRows.TryGetValue(key, out var rows) && index < rows.Length)
                {
                    rows[index] = rows[index] with { Value = FormatClassMemberValue(answer.Text, rows[index].Kind) };
                }
            }
        }
    }

    /// <summary>
    /// Re-evaluates all currently expanded user-class members in both Locals and Watch after a
    /// non-print Immediate statement runs in Break Mode (such as <c>box.Count = 55</c>), so
    /// cached class-member rows stay synchronized with Immediate and Hover (#636, #639).
    /// </summary>
    private void RefreshAllExpandedClassMembersAsync()
    {
        if (!_inBreak || SyncNativeImmediateState() || _nativeVbeMode)
        {
            return;
        }

        int epoch;
        List<(LocalKey Key, int Token, string Receiver, string[] Members)> localEntries = [];
        List<(WatchKey Key, int Token, string Receiver, string[] Members)> watchEntries = [];

        lock (_classLocalLock)
        {
            if (_classLocalRows.Count == 0 && _classWatchRows.Count == 0)
            {
                return;
            }

            epoch = _classLocalEpoch;

            foreach (var (key, rows) in _classLocalRows)
            {
                if (!_classLocalTokens.TryGetValue(key, out var token))
                {
                    continue;
                }

                var receiver = _classLocalReceivers.TryGetValue(key, out var rec) ? rec : key.Expression;
                var names = rows
                    .Where(row => row.Kind.Length > 0 && row.Expression.Length > 0)
                    .Select(row => row.Expression)
                    .ToArray();

                if (names.Length > 0)
                {
                    localEntries.Add((key, token, receiver, names));
                }
            }

            foreach (var (key, rows) in _classWatchRows)
            {
                if (!_classWatchTokens.TryGetValue(key, out var token))
                {
                    continue;
                }

                var receiver = _classWatchReceivers.TryGetValue(key, out var rec) ? rec : key.Expression;
                var names = rows
                    .Where(row => row.Kind.Length > 0 && row.Expression.Length > 0)
                    .Select(row => row.Expression)
                    .ToArray();

                if (names.Length > 0)
                {
                    watchEntries.Add((key, token, receiver, names));
                }
            }
        }

        if (localEntries.Count == 0 && watchEntries.Count == 0)
        {
            return;
        }

        _ = Task.Run(
            () =>
            {
                // Allow the triggering Immediate statement's host callback to unwind first.
                Thread.Sleep(40);

                if (_stopped || !_inBreak || SyncNativeImmediateState() || _nativeVbeMode)
                {
                    return;
                }

                var evaluated = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                var started = Environment.TickCount64;
                Interlocked.Increment(ref _silentImmediateReads);

                try
                {
                    IEnumerable<(string Receiver, string Member)> allQueries = localEntries
                        .SelectMany(entry => entry.Members.Select(member => (entry.Receiver, member)))
                        .Concat(
                            watchEntries.SelectMany(entry => entry.Members.Select(member => (entry.Receiver, member)))
                        );

                    foreach (var (receiver, member) in allQueries)
                    {
                        var fullExpr = $"{receiver}.{member}";

                        if (evaluated.ContainsKey(fullExpr))
                        {
                            continue;
                        }

                        lock (_classLocalLock)
                        {
                            if (_classLocalEpoch != epoch || !_inBreak)
                            {
                                return;
                            }
                        }

                        if (Environment.TickCount64 - started > 5000)
                        {
                            break;
                        }

                        var answer = EvaluateImmediateAway($"? {fullExpr}", ImmediateCaller.Locals, 2000);

                        if (answer.Ran && !answer.Failed)
                        {
                            evaluated[fullExpr] = answer.Text;
                        }
                    }
                }

                catch
                {
                    // Best-effort post-Immediate class member refresh.
                }

                finally
                {
                    Thread.Sleep(350);
                    Interlocked.Decrement(ref _silentImmediateReads);
                }

                if (evaluated.Count == 0)
                {
                    return;
                }

                _editorSurface?.RunOnHostThread(() =>
                {
                    if (_stopped || !_inBreak || _classLocalEpoch != epoch)
                    {
                        return;
                    }

                    var updatedLocals = false;
                    var updatedWatches = false;

                    lock (_classLocalLock)
                    {
                        if (_classLocalEpoch != epoch)
                        {
                            return;
                        }

                        foreach (var (key, token, receiver, _) in localEntries)
                        {
                            if (!_classLocalTokens.TryGetValue(key, out var currentToken) || currentToken != token || !_classLocalRows.TryGetValue(key, out var rows))
                            {
                                continue;
                            }

                            for (var i = 0; i < rows.Length; i++)
                            {
                                if (rows[i].Kind.Length > 0 && evaluated.TryGetValue($"{receiver}.{rows[i].Expression}", out var rawValue))
                                {
                                    var nextValue = FormatClassMemberValue(rawValue, rows[i].Kind);

                                    if (!string.Equals(rows[i].Value, nextValue, StringComparison.Ordinal))
                                    {
                                        rows[i] = rows[i] with { Value = nextValue };
                                        updatedLocals = true;
                                    }
                                }
                            }
                        }

                        foreach (var (key, token, receiver, _) in watchEntries)
                        {
                            if (!_classWatchTokens.TryGetValue(key, out var currentToken) || currentToken != token || !_classWatchRows.TryGetValue(key, out var rows))
                            {
                                continue;
                            }

                            for (var i = 0; i < rows.Length; i++)
                            {
                                if (rows[i].Kind.Length > 0 && evaluated.TryGetValue($"{receiver}.{rows[i].Expression}", out var rawValue))
                                {
                                    var nextValue = FormatClassMemberValue(rawValue, rows[i].Kind);

                                    if (!string.Equals(rows[i].Value, nextValue, StringComparison.Ordinal))
                                    {
                                        rows[i] = rows[i] with { Value = nextValue };
                                        updatedWatches = true;
                                    }
                                }
                            }
                        }
                    }

                    if (updatedLocals)
                    {
                        PublishLocals(stopped: true);
                    }

                    if (updatedWatches)
                    {
                        PublishWatches(stopped: true);
                    }
                });
            }
        );
    }

    private SurfaceWatchRow[] SurfaceWatches(IReadOnlyList<WatchReader.WatchRow> reading)
    {
        var rows = new List<SurfaceWatchRow>(reading.Count);

        lock (_classLocalLock)
        {
            var rootOrdinal = -1;

            for (var i = 0; i < reading.Count; i++)
            {
                var native = reading[i];

                if (native.Depth == 0)
                {
                    rootOrdinal++;
                }

                var key = new WatchKey(Math.Max(0, rootOrdinal), native.Context, native.Expression, native.Depth);
                var expanded = _classWatchRows.TryGetValue(key, out var members);
                rows.Add(
                    new SurfaceWatchRow(
                        native.Expression,
                        native.Value,
                        native.Type,
                        native.Context,
                        native.Depth,
                        native.Expandable,
                        expanded || native.Expanded,
                        i
                    )
                );

                if (expanded) rows.AddRange(members!);
            }
        }

        return [.. rows];
    }

    private void ToggleWatchFromPanel(
        int index,
        string expression,
        int depth,
        string? context = null,
        int? rootOrdinal = null
    )
    {
        var reading = _ghostReaders?.Watches;

        if (reading is null)
        {
            return;
        }

        var watchRootOrdinals = GhostReaderThread.BuildWatchRootOrdinals(reading);
        var resolvedIndex = GhostReaderThread.ResolveWatchRowIndex(
            reading,
            watchRootOrdinals,
            index,
            expression,
            depth,
            context,
            rootOrdinal
        );

        if (resolvedIndex < 0)
        {
            return;
        }

        index = resolvedIndex;
        var resolvedRootOrdinal = watchRootOrdinals[index];

        var watchRow = reading[index];
        var key = new WatchKey(resolvedRootOrdinal, watchRow.Context, expression, depth);
        bool collapsed;

        lock (_classLocalLock)
        {
            collapsed = _classWatchRows.Remove(key);

            if (collapsed)
            {
                _classWatchTokens.Remove(key);
                _classWatchReceivers.Remove(key);
            }
        }

        if (collapsed)
        {
            PublishWatches(stopped: _inBreak);
            return;
        }

        var receiver = QualifyTreeExpression(index, reading.Count, i => (reading[i].Expression, reading[i].Depth));
        var members = _inBreak
            && !watchRow.Expanded
            && watchRow.Value.Length == 0
            && IsSafeClassReceiverExpression(receiver)
            ? PublicClassMembers(watchRow.Type)
            : [];

        if (members.Length == 0)
        {
            _ghostReaders?.ToggleWatch(index, expression, depth, watchRow.Context, resolvedRootOrdinal);
            return;
        }

        if (SyncNativeImmediateState() || _nativeVbeMode)
        {
            lock (_classLocalLock)
            {
                _classWatchTokens[key] = ++_classLocalSerial;
                _classWatchReceivers[key] = receiver;
                _classWatchRows[key] = [new SurfaceWatchRow("Members", "<unavailable>", "", "", depth + 1)];
            }

            PublishWatches(stopped: _inBreak);
            return;
        }

        var epoch = _classLocalEpoch;
        int token;

        lock (_classLocalLock)
        {
            token = ++_classLocalSerial;
            _classWatchTokens[key] = token;
            _classWatchReceivers[key] = receiver;
            _classWatchRows[key] = [new SurfaceWatchRow("Loading members…", "", "", "", depth + 1)];
        }

        PublishWatches(stopped: _inBreak);

        _ = Task.Run(() =>
        {
            var rows = new List<SurfaceWatchRow>(members.Length);
            var started = Environment.TickCount64;
            Interlocked.Increment(ref _silentImmediateReads);

            try
            {
                foreach (var member in members)
                {
                    lock (_classLocalLock)
                    {
                        if (_classLocalEpoch != epoch || !_classWatchTokens.TryGetValue(key, out var current) || current != token) return;
                    }

                    if (Environment.TickCount64 - started > 15_000)
                    {
                        rows.Add(new SurfaceWatchRow("More members", "Not read (time limit)", "", "", depth + 1));
                        break;
                    }

                    var answer = EvaluateImmediateAway($"? {receiver}.{member.Name}", ImmediateCaller.Locals, 3000);
                    var value = answer.Ran && !answer.Failed ? FormatClassMemberValue(answer.Text, member.Kind) : "<unavailable>";
                    rows.Add(new SurfaceWatchRow(member.Name, value, member.Kind, "", depth + 1));
                }
            }

            catch
            {
                rows.Add(new SurfaceWatchRow("Members", "<unavailable>", "", "", depth + 1));
            }

            finally
            {
                Thread.Sleep(500);
                Interlocked.Decrement(ref _silentImmediateReads);
            }

            _editorSurface?.RunOnHostThread(() =>
            {
                if (!_inBreak || _classLocalEpoch != epoch) return;

                lock (_classLocalLock)
                {
                    if (!_classWatchTokens.TryGetValue(key, out var current) || current != token) return;

                    _classWatchRows[key] = [.. rows];
                }

                PublishWatches(stopped: true);
            });
        });
    }

    private void EditWatchFromPanel(int index, string expression, string? context)
    {
        var readers = _ghostReaders;
        var surface = _editorSurface;

        if (readers is null || surface is null || IsResetPending || (!_inBreak && EffectiveProjectMode() != DesignMode))
        {
            return;
        }

        _ = Task.Run(async () =>
        {
            bool selected;

            try
            {
                selected = await readers
                    .SelectWatchAsync(index, expression, string.IsNullOrEmpty(context) ? null : context)
                    .ConfigureAwait(false);
            }

            catch
            {
                selected = false;
            }

            if (!selected)
            {
                Log.Info($"watch: edit skipped because '{expression}' at index {index} could not be selected");
                return;
            }

            surface.RunOnHostThread(() =>
            {
                if (!_stopped && !_nativeVbeMode && !IsResetPending)
                {
                    RunCommand("editWatch", null);
                }
            });
        });
    }

    private void DeleteWatchFromPanel(int index, string expression, string? context)
    {
        var readers = _ghostReaders;
        var surface = _editorSurface;

        if (readers is null || surface is null || IsResetPending || (!_inBreak && EffectiveProjectMode() != DesignMode))
        {
            return;
        }

        lock (_classLocalLock)
        {
            _classWatchRows.Clear();
            _classWatchTokens.Clear();
            _classWatchReceivers.Clear();
        }

        _ = Task.Run(
            async () =>
            {
                bool selected;

                try
                {
                    selected = await readers
                        .SelectWatchAsync(index, expression, string.IsNullOrEmpty(context) ? null : context)
                        .ConfigureAwait(false);
                }

                catch
                {
                    selected = false;
                }

                if (!selected)
                {
                    Log.Info($"watch: delete skipped because '{expression}' at index {index} could not be selected");
                    return;
                }

                WatchPaneRestoreScope? restorePane = null;
                var executed = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);

                if (!surface.RunOnHostThread(() =>
                    {
                        if (_stopped || _nativeVbeMode || IsResetPending)
                        {
                            executed.TrySetResult(false);
                            return;
                        }

                        restorePane = _inBreak ? PreparePaneForWatchCommand(VbeCommands.Command.EditWatch, inBreakNow: true, forceEditorCaret: false) : null;
                        _holdGhostFocusReclaimUntilMs = Environment.TickCount64 + 150;
                        var outcome = VbeCommands.ExecuteDeleteWatch(_editor, _watchPalette);
                        Log.Info($"watch: delete '{expression}' -> ran={outcome.Ran} ({outcome.Detail})");
                        executed.TrySetResult(outcome.Ran);
                    }))
                {
                    _holdGhostFocusReclaimUntilMs = 0;
                    restorePane?.Dispose();
                    return;
                }

                if (!await executed.Task.ConfigureAwait(false))
                {
                    surface.RunOnHostThread(() =>
                    {
                        _holdGhostFocusReclaimUntilMs = 0;
                        restorePane?.Dispose();
                        ScheduleReclaimStolenFocus();
                    });
                    return;
                }

                // VBE7 posts WM_COMMAND from CommandBarControl.Execute; give the host message pump a
                // short beat to remove the row while Watches VbaWindow still holds focus before
                // restoring ActiveCodePane, reclaiming WebView2 focus, and re-walking Watches.
                await Task
                    .Delay(60)
                    .ConfigureAwait(false);

                if (!surface.RunOnHostThread(() =>
                    {
                        _holdGhostFocusReclaimUntilMs = 0;
                        restorePane?.Dispose();
                        ScheduleReclaimStolenFocus();

                        if (_stopped || _nativeVbeMode || IsResetPending)
                        {
                            return;
                        }

                        _ghostReaders?.InvalidateTail();

                        if (_inBreak || EffectiveProjectMode() == DesignMode)
                        {
                            _ghostReaders?.SetLocalsEnabled(_inBreak);
                            _ghostReaders?.Resume();
                            _ghostReaders?.RequestRead();
                        }
                    }))
                {
                    restorePane?.Dispose();
                }
            }
        );
    }

    private void ClearClassLocalExpansions()
    {
        lock (_classLocalLock)
        {
            _classLocalEpoch++;
            _classLocalRows.Clear();
            _classLocalTokens.Clear();
            _classLocalReceivers.Clear();
            _classWatchRows.Clear();
            _classWatchTokens.Clear();
            _classWatchReceivers.Clear();
        }
    }
}
