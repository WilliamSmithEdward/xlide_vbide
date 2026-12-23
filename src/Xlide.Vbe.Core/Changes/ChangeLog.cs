using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace Xlide.Vbe.Core.Changes;

/// <summary>What happened to a module.</summary>
public enum ChangeKind
{
    /// <summary>Its code was written.</summary>
    Written,

    /// <summary>The module came into the project.</summary>
    Added,

    /// <summary>The module left it.</summary>
    Removed,

    /// <summary>The module is the same one under a different name.</summary>
    Renamed
}

/// <summary>One module's before and after within a round.</summary>
/// <param name="Module">The module's name at the time.</param>
/// <param name="Kind">What happened to it.</param>
/// <param name="Before">Key of the text it held when the round began, or null when it did not exist.</param>
/// <param name="After">Key of the text it held when the round ended, or null when it no longer exists.</param>
/// <param name="From">What it was called when the round began, when that is not what it is called now.</param>
/// <param name="ComponentKind">
/// What sort of component it is - "standard", "class", "form", "document" - or null where the
/// recording site did not know. Restore needs it for exactly one thing: re-adding a module that
/// was removed, where adding the wrong sort silently produces a module that cannot hold what the
/// text says (a class's Friend members, a form's code-behind).
/// </param>
public sealed record ChangeEntry(
    string Module,
    ChangeKind Kind,
    string? Before,
    string? After,
    string? From = null,
    string? ComponentKind = null
);

/// <summary>
/// One module's state at a restore boundary: what to make true again.
/// </summary>
/// <param name="Module">Its name at the boundary, which is the name to restore.</param>
/// <param name="NameNow">The name the log last saw it under, when a rename since moved it.</param>
/// <param name="ExistedAtBoundary">
/// Whether it existed at the boundary at all. False means it arrived afterwards, so restoring
/// means removing it.
/// </param>
/// <param name="TextKey">
/// Key of its text at the boundary. Null with <paramref name="ExistedAtBoundary"/> true means
/// the text never changed after the boundary - only the name did - so there is nothing to write.
/// </param>
/// <param name="ComponentKind">Its kind, from the first entry after the boundary that knew.</param>
public sealed record RestoreTarget(
    string Module,
    string NameNow,
    bool ExistedAtBoundary,
    string? TextKey,
    string? ComponentKind
);

/// <summary>
/// One round: a stretch of writes by one author, ended by a snapshot, by the author changing, by
/// a save, or by a long enough silence.
/// </summary>
public sealed record ChangeRound(
    int Number,
    DateTimeOffset Started,
    DateTimeOffset Ended,
    string Author,
    string? Label,
    bool Open,
    IReadOnlyList<ChangeEntry> Entries
);

/// <summary>
/// A record of what happened to a project's module code, by whom, in rounds.
///
/// IN MEMORY, AND IT WRITES NOTHING ANYWHERE. It began as a file under the product's own data
/// directory, which was wrong for a reason worth keeping written down: nothing in production may
/// depend on an external log file (the owner, 2026-08-22). A pane that only works while a file it
/// wrote is still on disk has a second way to be wrong, and a shipped feature reading what is
/// otherwise a developer artifact is a category error however tidy the directory looks. So the log
/// lives in the session and goes when the session does - which is the span it is for: reviewing
/// what an agent is doing while it does it.
///
/// IT NEVER WRITES TO THE WORKBOOK EITHER. It says what changed and holds the text from before so
/// it can be read; every operation that could put text back belongs to whoever is reading it - the
/// developer through the editor, an agent through the write route. That is the whole reason it can
/// be trusted: nothing in here can lose work, because nothing in here writes any.
///
/// WHAT IT COSTS is one copy of a module's text the first time a round touches it, and nothing at
/// all for modules nobody edited. Texts are kept by content, so a module written five times in one
/// round costs one before and one after, and an after that becomes the next round's before is one
/// copy between them. Past <see cref="LargestHeldBytes"/> the oldest rounds let their texts go and
/// say so, which is a log ageing rather than a session growing without bound.
/// </summary>
public sealed class ChangeLog
{
    /// <summary>The author recorded when a caller did not say who it was.</summary>
    public const string Unattributed = "unattributed";

    /// <summary>
    /// How long a silence ends a round when nobody says so. Long enough that a developer thinking
    /// between edits stays in one round, short enough that a morning's work is not one round.
    /// </summary>
    public static readonly TimeSpan Silence = TimeSpan.FromMinutes(5);

    /// <summary>
    /// How much module text one project's log holds before the oldest rounds let theirs go.
    ///
    /// Nothing evicts this for us now that it is memory rather than disk, and the texts are the
    /// only part with any size to them: at VBA's per-module ceiling one copy is about 1.5 MB, so
    /// 64 covers a long session over a large module without being able to run a host out of
    /// memory. A round whose texts have gone keeps its entries and says the text is no longer
    /// held, which the pane draws rather than hiding.
    /// </summary>
    public const long LargestHeldBytes = 64L * 1024 * 1024;
    private readonly List<ChangeRound> _rounds = [];
    private readonly List<ChangeEntry> _open = [];
    private readonly Dictionary<string, string> _texts = [with(StringComparer.Ordinal)];
    private long _held;
    private long _supersededBytes;
    private int _agedThrough;
    private int _number;
    private string _author = Unattributed;
    private string? _label;
    private DateTimeOffset _started;
    private DateTimeOffset _touched;
    private bool _running;

    /// <summary>The newest round marked reviewed, or zero when none has been.</summary>
    public int AcceptedAt { get; private set; }

    /// <summary>How much module text this log is holding, in bytes.</summary>
    public long HeldBytes => _held;

    /// <summary>
    /// Records what a write did to a module, opening a round when one is not already running.
    ///
    /// The FIRST time a round touches a module its previous text is kept, and later writes in the
    /// same round only move the after. So a round says what it did to a module, once, however many
    /// times an agent rewrote it while thinking.
    /// </summary>
    public void Record(
        string module,
        ChangeKind kind,
        string? before,
        string? after,
        string? by,
        DateTimeOffset now,
        string? from = null,
        string? componentKind = null
    )
    {
        ArgumentException.ThrowIfNullOrEmpty(module);

        var author = string.IsNullOrWhiteSpace(by) ? Unattributed : by.Trim();

        // A DIFFERENT HAND IS A DIFFERENT ROUND. Agent, then the developer by hand, then the agent
        // again is three rounds and not two - which is what lets someone read the log and see
        // their own edit sitting between two of an agent's, rather than folded into either.
        if (
            _running
            && (!string.Equals(_author, author, StringComparison.OrdinalIgnoreCase) || now - _touched > Silence)
        )
        {
            Close(null, _touched);
        }

        if (!_running)
        {
            _number++;
            _author = author;
            _label = null;
            _started = now;
            _running = true;
            _open.Clear();
        }

        _touched = now;

        // A RENAME MOVES THE ENTRY RATHER THAN STARTING ANOTHER, unless an intervening entry
        // already referenced the old boundary name, the old current name, or the new target name
        // (for example a same-round swap A <-> B or Rename -> Add -> Rename). In that case append
        // the rename chronologically so RestoreTargets replays every identity edge in order.
        if (kind == ChangeKind.Renamed && from is { Length: > 0 })
        {
            var fromIndex = FindActiveOpenIndex(from);

            if (fromIndex >= 0)
            {
                var moved = _open[fromIndex];
                var conflictAfter = false;

                for (var i = fromIndex + 1; i < _open.Count; i++)
                {
                    var later = _open[i];

                    if (
                        NamesMatch(later.Module, moved.Module)
                        || NamesMatch(later.Module, moved.From)
                        || NamesMatch(later.Module, module)
                        || NamesMatch(later.From, moved.Module)
                        || NamesMatch(later.From, moved.From)
                        || NamesMatch(later.From, module)
                    )
                    {
                        conflictAfter = true;
                        break;
                    }
                }

                if (!conflictAfter)
                {
                    var settledFrom = moved.Kind == ChangeKind.Added || NamesMatch(module, moved.From)
                        ? null
                        : moved.From ?? from;

                    if (
                        settledFrom is null
                            && moved.Kind == ChangeKind.Renamed
                            && moved.Before is null
                            && moved.After is null
                    )
                    {
                        _open.RemoveAt(fromIndex);
                        return;
                    }

                    _open[fromIndex] = moved with
                    {
                        Module = module,
                        // A module added in this round had no boundary name, and a module renamed
                        // back to its starting name is no longer renamed.
                        From = settledFrom,
                        ComponentKind = moved.ComponentKind ?? componentKind
                    };
                    return;
                }

                _open.Add(
                    new ChangeEntry(module, ChangeKind.Renamed, null, null, from, moved.ComponentKind ?? componentKind)
                );
                return;
            }
        }

        // Only coalesce with an active (non-removed) entry of the same name. A removed entry
        // freed the name, so a subsequent add or rename starts a fresh identity after it.
        var activeIndex = FindActiveOpenIndex(module);
        var already = activeIndex >= 0 ? _open[activeIndex] : null;

        // Added then removed in the same round: keep both entries in order so RestoreTargets sees
        // Existed = false (preventing a phantom module) while the audit trail stays accurate.
        if (already is { Kind: ChangeKind.Added } && kind == ChangeKind.Removed)
        {
            var removedBefore = Keep(before) ?? already.After;
            _open.Add(
                new ChangeEntry(
                    module,
                    ChangeKind.Removed,
                    removedBefore,
                    null,
                    null,
                    componentKind ?? already.ComponentKind
                )
            );
            return;
        }

        var beforeKey = already switch
        {
            null => Keep(before),
            { Kind: ChangeKind.Added } => null,
            _ => already.Before ?? Keep(before)
        };
        var afterKey = Keep(after);

        if (
            already?.After is { Length: > 0 } oldAfter
            && !string.Equals(oldAfter, afterKey, StringComparison.Ordinal)
            && _texts.TryGetValue(oldAfter, out var oldText)
        )
        {
            _supersededBytes += oldText.Length * 2L;
        }

        var was = already?.Kind ?? kind;

        // Added then written in one round is still an add; written then removed is a removal; and
        // a module renamed and then written settles to Written while keeping From.
        var settled = kind == ChangeKind.Removed
            ? ChangeKind.Removed
            : was == ChangeKind.Added
                ? ChangeKind.Added
                : was == ChangeKind.Renamed && kind == ChangeKind.Written
                    ? ChangeKind.Written
                    : was == ChangeKind.Renamed ? ChangeKind.Renamed : kind;

        var updated = new ChangeEntry(
            module,
            settled,
            beforeKey,
            afterKey,
            already?.From ?? (kind == ChangeKind.Renamed ? from : null),
            already?.ComponentKind ?? componentKind
        );

        if (activeIndex >= 0)
        {
            _open[activeIndex] = updated;
        }

        else
        {
            _open.Add(updated);
        }

        if (_held > LargestHeldBytes && _supersededBytes >= LargestHeldBytes / 4)
        {
            _supersededBytes = 0;
            SweepDeadTexts();
        }
    }

    private static bool NamesMatch(string? a, string? b) =>
        a is { Length: > 0 } && b is { Length: > 0 } && string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    private int FindActiveOpenIndex(string module)
    {
        for (var i = _open.Count - 1; i >= 0; i--)
        {
            if (string.Equals(_open[i].Module, module, StringComparison.OrdinalIgnoreCase))
            {
                return _open[i].Kind == ChangeKind.Removed ? -1 : i;
            }
        }

        return -1;
    }

    /// <summary>
    /// Ends the round that is running, with a label if the caller has one. Does nothing when no
    /// round is running, so a caller may say "that was one round" as often as it likes.
    /// </summary>
    public void Close(string? label, DateTimeOffset now)
    {
        if (!_running)
        {
            return;
        }

        _label = string.IsNullOrWhiteSpace(label) ? _label : label.Trim();
        _rounds.Add(new ChangeRound(_number, _started, now, _author, _label, false, [.. _open]));

        _running = false;
        _open.Clear();
        _supersededBytes = 0;
        Age();
    }

    /// <summary>
    /// Marks every round so far as reviewed. None of them are removed - a log that deletes its own
    /// past is not one - so what this changes is where a reader starts counting from.
    /// </summary>
    public void Accept(DateTimeOffset now)
    {
        Close(null, now);
        AcceptedAt = _number;
    }

    /// <summary>
    /// How many rounds this log holds, the one still running included.
    ///
    /// SO THAT A TRUNCATED VIEW CAN SAY IT IS ONE. `Rounds` takes a limit and quietly stops at it,
    /// which makes "these are the newest two hundred" and "these are all of them" the same answer
    /// - and this log's whole stance is that it says what it cannot show rather than going quiet
    /// (the same reason a round whose text has gone reports `held: false`). A reader with 401
    /// rounds and 200 in hand had no way to know, and neither did an agent told to review them.
    /// </summary>
    public int RoundCount => _rounds.Count + (_running ? 1 : 0);

    /// <summary>Every round, newest first, with the one still running - if any - at the front.</summary>
    public IReadOnlyList<ChangeRound> Rounds(int limit = 200)
    {
        if (limit <= 0)
        {
            return [];
        }

        var all = new List<ChangeRound>();

        if (_running)
        {
            all.Add(new ChangeRound(_number, _started, _touched, _author, _label, true, [.. _open]));
        }

        for (var at = _rounds.Count - 1; at >= 0 && all.Count < limit; at--)
        {
            all.Add(_rounds[at]);
        }

        return all;
    }

    /// <summary>A text this log holds, or null when it never held one or has let it go.</summary>
    public string? TextOf(string? key) => key is { Length: > 0 } && _texts.TryGetValue(key, out var held) ? held : null;

    /// <summary>The newest closed round's number, or zero when none has closed.</summary>
    public int NewestClosedRound => _rounds.Count > 0 ? _rounds[^1].Number : 0;

    /// <summary>
    /// What each module held at a boundary, worked out from the rounds after it.
    ///
    /// The boundary is "after round <paramref name="boundary"/> ended" - zero meaning before the
    /// log's first round. Only modules TOUCHED after the boundary come back, because everything
    /// else already holds its boundary state: a module's text at the boundary is the BEFORE of
    /// the first round after it that touched it, which is the one fact the log was built to keep.
    ///
    /// A restore is planned from this and applied by the session, never here: this log still
    /// writes nothing, holds no undo stack, and cannot lose work. What changed on 2026-08-30 is
    /// that acting on its answers stopped being left entirely to the reader (the owner: "full
    /// ability to restore from any arbitrary snapshot") - and the acting half lives with the
    /// session's write path, where every guard already is.
    ///
    /// RENAMES ARE FOLLOWED, not treated as new modules. An identity is tracked from its name at
    /// the boundary through every rename since, so "restore Ledger" finds the module now called
    /// Accounts and knows to carry the name back too. A PURE rename entry holds no text, so it
    /// settles the identity's existence and not its text - the text settles at the first entry
    /// after the boundary that actually carries a before.
    ///
    /// Only CLOSED rounds are read. The caller closes the running round first, so a restore is
    /// planned against a complete record and lands as a round of its own.
    /// </summary>
    public IReadOnlyList<RestoreTarget> RestoreTargets(int boundary) => RestoreTargets(boundary, includeOpen: false);

    /// <summary>
    /// As above, optionally reading the round still running as well.
    ///
    /// A RESTORE closes the running round first and never wants this. The SUMMARY does: "what
    /// has changed since the accept mark" includes the writes of the round in flight, and a
    /// count that goes quiet while somebody is typing under-reports exactly when it is being
    /// looked at.
    /// </summary>
    public IReadOnlyList<RestoreTarget> RestoreTargets(int boundary, bool includeOpen)
    {
        // A LIST, not a name-keyed map, because a name is not an identity: remove Ledger, add a
        // new Ledger, and there are two modules in this story with one name between them. Keyed
        // by name, the reborn one's first touch would clobber the original's settled state. So
        // identities accumulate here and only the CURRENT name is a map, dropped on removal so a
        // rebirth starts a fresh identity - the removes-then-adds apply order sorts them out.
        var identities = new List<Identity>();
        var byCurrentName = new Dictionary<string, Identity>(StringComparer.OrdinalIgnoreCase);

        var rounds = includeOpen && _running
            ? _rounds.Append(new ChangeRound(_number, _started, _touched, _author, _label, true, [.. _open]))
            : _rounds.AsEnumerable();

        foreach (var round in rounds)
        {
            if (round.Number <= boundary)
            {
                continue;
            }

            foreach (var entry in round.Entries)
            {
                // The name this entry began the round under links it to an identity the walk
                // already knows; an Added entry always starts a fresh identity even if an earlier
                // entry in the same round happened to touch that name.
                var startName = entry.From ?? entry.Module;
                Identity? identity;

                if (entry.Kind == ChangeKind.Added || !byCurrentName.TryGetValue(startName, out identity))
                {
                    identity = new Identity
                    {
                        BoundaryName = startName,
                        NameNow = startName,
                        // The first touch says whether it existed at the boundary: a module that
                        // ARRIVED in this round did not; a write, rename or removal can only
                        // happen to something standing.
                        Existed = entry.Kind != ChangeKind.Added
                    };
                    identities.Add(identity);
                    byCurrentName[startName] = identity;
                }

                if (!identity.TextSettled && (entry.Before is not null || entry.Kind == ChangeKind.Added))
                {
                    // The before of the first text-carrying touch is the boundary text. A pure
                    // rename's null is a gap, not an absence, so it does not settle this.
                    identity.TextKey = entry.Before;
                    identity.TextSettled = true;
                }

                identity.Kind ??= entry.ComponentKind;

                // A rename moves the identity's current name; later rounds meet it there.
                if (!string.Equals(entry.Module, identity.NameNow, StringComparison.OrdinalIgnoreCase))
                {
                    byCurrentName.Remove(identity.NameNow);
                    byCurrentName[entry.Module] = identity;
                    identity.NameNow = entry.Module;
                }

                // A removal frees the name: whatever answers to it afterwards is a new module.
                if (entry.Kind == ChangeKind.Removed)
                {
                    identity.Removed = true;
                    byCurrentName.Remove(identity.NameNow);
                }
            }
        }

        return
        [
            .. identities
                // An identity added and removed after the boundary never existed there and does not
                // exist now; emitting its stale NameNow would delete an unrelated module that reused it.
                // An existing identity only renamed away and back with no text change is already home.
                .Where(
                    one => (one.Existed || !one.Removed)
                        && !(one.Existed
                            && !one.Removed
                            && !one.TextSettled
                            && NamesMatch(one.BoundaryName, one.NameNow))
                )
                .Select(
                    one => new RestoreTarget(
                        one.BoundaryName,
                        // A removed identity that existed at the boundary has no live component under its
                        // pre-removal name; restore it under BoundaryName so it cannot hijack a live rename.
                        one.Removed
                            ? one.BoundaryName
                            : one.NameNow,
                        one.Existed,
                        // An identity that existed and never settled a text changed only its name.
                        one.Existed
                            ? one.TextKey
                            : null,
                        one.Kind
                    )
                )
                .OrderBy(target => target.Module, StringComparer.OrdinalIgnoreCase)
        ];
    }

    /// <summary>One module's story since a restore boundary, while the walk is still telling it.</summary>
    private sealed class Identity
    {
        public required string BoundaryName { get; init; }
        public required string NameNow { get; set; }
        public required bool Existed { get; init; }
        public bool Removed { get; set; }
        public bool TextSettled { get; set; }
        public string? TextKey { get; set; }
        public string? Kind { get; set; }
    }

    /// <summary>Keeps a text under a key of its own content, and answers that key.</summary>
    private string? Keep(string? text)
    {
        if (text is null)
        {
            return null;
        }

        // Stream UTF-8 bytes in fixed stack chunks so hashing large modules never allocates a
        // full-module byte[] on the Large Object Heap.
        using var sha = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var encoder = Encoding.UTF8.GetEncoder();
        Span<byte> buffer = stackalloc byte[4096];
        var span = text.AsSpan();

        while (!span.IsEmpty)
        {
            encoder.Convert(span, buffer, flush: false, out var charsUsed, out var bytesUsed, out _);

            if (bytesUsed > 0)
            {
                sha.AppendData(buffer[..bytesUsed]);
            }

            span = span[charsUsed..];
        }

        encoder.Convert([], buffer, flush: true, out _, out var finalBytes, out _);

        if (finalBytes > 0)
        {
            sha.AppendData(buffer[..finalBytes]);
        }

        Span<byte> digest = stackalloc byte[32];
        sha.GetHashAndReset(digest);
        var key = Convert
            .ToHexString(digest)
            .ToLowerInvariant();

        if (_texts.TryAdd(key, text))
        {
            _held += text.Length * 2L;
        }

        return key;
    }

    /// <summary>
    /// The oldest rounds let their texts go, until what is held is back inside the budget.
    ///
    /// The ROUNDS stay: they are the record, and they cost almost nothing. What goes is the text,
    /// which is the only part with size - and an entry whose text has gone says so rather than
    /// drawing an empty comparison, because a log that quietly stops being able to show something
    /// is worse than one that says it cannot.
    /// </summary>
    private void Age()
    {
        if (_held <= LargestHeldBytes)
        {
            return;
        }

        var refs = BuildLiveRefCounts();

        // Sweep any keys no longer referenced by any live or open round (for example intermediate
        // texts superseded within a coalesced open round) before retiring closed rounds, even when
        // only one round exists and cannot itself be retired.
        SweepDeadTexts(refs);

        void Release(string? key)
        {
            if (key is not { Length: > 0 } || !refs.TryGetValue(key, out var remaining))
            {
                return;
            }

            remaining--;

            if (remaining > 0)
            {
                refs[key] = remaining;
                return;
            }

            refs.Remove(key);

            if (_texts.Remove(key, out var evicted))
            {
                _held -= evicted.Length * 2L;
            }
        }

        while (_held > LargestHeldBytes && _agedThrough < _rounds.Count - 1)
        {
            foreach (var entry in _rounds[_agedThrough].Entries)
            {
                Release(entry.Before);
                Release(entry.After);
            }

            _agedThrough++;
        }
    }

    private Dictionary<string, int> BuildLiveRefCounts()
    {
        var refs = new Dictionary<string, int>(StringComparer.Ordinal);

        void Count(string? key)
        {
            if (key is { Length: > 0 })
            {
                refs[key] = refs.GetValueOrDefault(key) + 1;
            }
        }

        for (var at = _agedThrough; at < _rounds.Count; at++)
        {
            foreach (var entry in _rounds[at].Entries)
            {
                Count(entry.Before);
                Count(entry.After);
            }
        }

        foreach (var entry in _open)
        {
            Count(entry.Before);
            Count(entry.After);
        }

        return refs;
    }

    private void SweepDeadTexts(Dictionary<string, int>? liveRefs = null)
    {
        var refs = liveRefs ?? BuildLiveRefCounts();

        foreach (var key in _texts.Keys
            .Where(key => !refs.ContainsKey(key))
            .ToList())
        {
            _held -= _texts[key].Length * 2L;
            _texts.Remove(key);
        }
    }
}
