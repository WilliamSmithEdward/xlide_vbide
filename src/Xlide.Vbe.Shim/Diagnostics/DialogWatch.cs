using System.Runtime.InteropServices;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Diagnostics;

/// <summary>
/// Finds the native dialogs standing in this process, and dismisses one by button.
///
/// Every route that reads the session marshals to the host thread and gives up after three
/// seconds. That is honest but blind: a modal dialog owns the host thread until something
/// answers it, so the one moment a person most wants to know what is happening is the moment
/// every other route can only say "the host thread did not answer in time". Twice in one day
/// a probe left a dialog standing - an Add Watch whose filler mis-parsed its arguments, a
/// Macros dialog raised by a Run with the caret on line one - and both times the editor
/// simply stopped, with nothing able to say why.
///
/// Nothing here touches the host thread. Window enumeration, class and caption reads, and a
/// posted button click all work from any thread, which is exactly why this can answer while
/// the editor is stuck. That also makes it the one instrument that stays useful during the
/// failure it was built for.
/// </summary>
internal static unsafe class DialogWatch
{
    /// <summary>The window class every common dialog and VBA dialog uses.</summary>
    private const string DialogClass = "#32770";

    /// <summary>BM_CLICK, posted rather than sent: a click that opens another modal must not
    /// block the api's own thread inside the nested loop it starts.</summary>
    private const uint BmClick = 0x00F5;

    /// <summary>One dialog: what it is, what it says, and which buttons would answer it.</summary>
    public sealed record DialogRow(
        string Window,
        string Caption,
        string Text,
        string[] Buttons,
        bool Enabled,
        int[]? ButtonIds = null
    );

    // Standard Win32 MessageBox / dialog button control IDs (locale-independent, #528).
    private const int IdOk = 1;
    private const int IdCancel = 2;
    private const int IdYes = 6;
    private const int IdNo = 7;
    private const int IdClose = 8;
    private const int IdHelp = 9;
    private const int IdContinue = 11;

    /// <summary>
    /// Buttons that only acknowledge. A dialog offering nothing else is a NOTICE, not a question:
    /// it has already happened, and pressing OK changes nothing but the fact that it is on screen.
    /// Includes common localized Help button captions as a fallback when a custom VBE dialog
    /// assigns a non-standard control ID to its Help button (#528).
    /// </summary>
    private static readonly string[] Acknowledgements = [
        "OK", "Help", "Close", "Continue", "ヘルプ", "Hilfe", "Aide", "Ayuda", "Guida", "Ajuda", "Справка", "도움말", "帮助",
        "說明", "تعليمات", "עזרה", "Trợ giúp", "Bantuan", "सहायता", "मदद", "সাহায্য", "मदत", "సహాయం", "مدد", "Msaada",
        "Taimako"
    ];

    /// <summary>
    /// Buttons that decline. Preferred on a real question, because declining is the answer that
    /// cannot destroy anything.
    /// </summary>
    private static readonly string[] Declines = ["Cancel", "No", "Close"];

    /// <summary>Buttons that agree. Only ever pressed inside <see cref="ExpectingConfirmation"/>,
    /// where the thing being agreed to is the thing this product just asked for.</summary>
    private static readonly string[] Confirmations = ["OK", "Yes", "Continue"];
    private static int _expecting;
    private static long _expectingUntil;

    /// <summary>
    /// Says that a confirmation raised in the next moment is the confirmation of a command THIS
    /// PRODUCT deliberately issued, so agreeing to it is finishing what we started rather than
    /// deciding something on the developer's behalf.
    ///
    /// WHY THE SCOPE RATHER THAN THE CAPTION. The obvious version matches the dialog's text -
    /// "This action will reset your project" - and that text is localised, so it would work here
    /// and quietly stop working on a German or Japanese Office, leaving exactly the deadlock this
    /// exists to prevent on the machines least able to report it. A scope held around our own call
    /// needs no words at all.
    ///
    /// TIME-BOUNDED, because the dialog is answered by another thread and a scope that leaked
    /// would turn every later question into a yes. Five seconds is far longer than the gap
    /// between issuing a command and its confirmation appearing, and far shorter than the gap to
    /// anything a developer would raise next.
    /// </summary>
    /// <remarks>
    /// IT ALSO ANSWERS, and that is not a convenience. Until now this only decided WHAT an
    /// answerer would press, and the only answerer is the api's rescue for a request stuck behind
    /// a dialog - so the mechanism worked exactly where a request happened to be in flight and
    /// nowhere else. A caller with no request behind it - a timer, a poll, anything reacting to
    /// the editor rather than to somebody asking - would have issued its command, raised a
    /// confirmation, and left the host thread parked on a modal nobody was going to press.
    ///
    /// So the scope carries its own short-lived watcher on a pool thread. What it will press is
    /// tightly bounded, because pressing OK on the wrong dialog is the one thing worse than
    /// pressing nothing:
    ///
    ///   only a dialog that was NOT already standing when the scope opened, so a question the
    ///     developer raised a moment earlier is never touched;
    ///   only ONE, after which the watcher stops, so a scope cannot become a policy;
    ///   only until the scope is disposed or its deadline passes.
    /// </remarks>
    public static IDisposable ExpectingConfirmation(int forMs = 5000)
    {
        Interlocked.Increment(ref _expecting);
        var deadline = Environment.TickCount64 + forMs;

        while (true)
        {
            var current = Volatile.Read(ref _expectingUntil);

            if (current >= deadline)
            {
                break;
            }

            if (Interlocked.CompareExchange(ref _expectingUntil, deadline, current) == current)
            {
                break;
            }
        }

        var expectation = new Expectation();

        // What was ALREADY on screen. Anything in here is somebody else's question.
        var standing = new HashSet<string>(StringComparer.Ordinal);

        try
        {
            foreach (var dialog in Dialogs())
            {
                standing.Add(dialog.Window);
            }
        }

        catch
        {
            // A window list that will not read leaves the set empty, which only makes the
            // watcher more cautious: every dialog then looks pre-existing and none is pressed.
            return expectation;
        }

        // A plain blocking loop rather than an async one: this file is compiled unsafe, so it
        // cannot await, and a pool thread sleeping 60ms at a time for a few seconds is what the
        // pool is for.
        _ = Task.Run(
            () =>
            {
                var until = Environment.TickCount64 + forMs;

                while (Environment.TickCount64 < until && !expectation.Closed)
                {
                    try
                    {
                        foreach (var dialog in Dialogs())
                        {
                            if (standing.Contains(dialog.Window) || SafeAnswerFor(dialog) is not { } press)
                            {
                                continue;
                            }

                            Log.Info(
                                $"dialog watch: \"{dialog.Caption}\" arrived inside an expected "
                                    + $"confirmation; answering with {press}"
                            );

                            if (DismissWindow(dialog.Window, press))
                            {
                                return;
                            }
                        }
                    }

                    catch
                    {
                        // The window list is a best effort; a tick that cannot read it tries again.
                    }

                    Thread.Sleep(60);
                }
            }
        );

        return expectation;
    }

    /// <summary>
    /// Scoped safety net for break-mode Edit-and-Continue COM writes (#607). If VBE7 raises a
    /// brand-new confirmation prompt (such as "This action will reset your project, proceed anyway?")
    /// during our ReplaceLine/InsertLines/DeleteLines call, immediately declines it via its
    /// locale-independent Cancel/No control ID so VBE7 aborts the write atomically without resetting
    /// the project or hanging the host thread.
    /// </summary>
    public static ConfirmationDecliner DecliningConfirmations(int forMs = 5000)
    {
        var decliner = new ConfirmationDecliner();
        var standing = new HashSet<string>(StringComparer.Ordinal);

        try
        {
            foreach (var dialog in Dialogs())
            {
                standing.Add(dialog.Window);
            }
        }

        catch
        {
            return decliner;
        }

        _ = Task.Run(
            () =>
            {
                var until = Environment.TickCount64 + forMs;

                while (Environment.TickCount64 < until && !decliner.Closed)
                {
                    try
                    {
                        foreach (var dialog in Dialogs())
                        {
                            if (standing.Contains(dialog.Window) || IsNotice(dialog))
                            {
                                continue;
                            }

                            var decline = FindButtonByControlId(dialog, IdCancel, IdNo, IdClose)
                                ?? Declines.FirstOrDefault(
                                    button => dialog.Buttons.Contains(button, StringComparer.OrdinalIgnoreCase)
                                );

                            if (decline is null)
                            {
                                continue;
                            }

                            Log.Info(
                                $"dialog watch: \"{dialog.Caption}\" arrived during break-mode write; declining with {decline}"
                            );

                            if (DismissWindow(dialog.Window, decline))
                            {
                                decliner.MarkDeclined();
                                return;
                            }
                        }
                    }

                    catch
                    {
                        // Best-effort enumeration; retry until the scope closes.
                    }

                    Thread.Sleep(25);
                }
            }
        );

        return decliner;
    }

    /// <summary>Scope returned by <see cref="DecliningConfirmations"/>.</summary>
    public sealed class ConfirmationDecliner : IDisposable
    {
        private int _closed;
        private int _declined;

        public bool Closed => Volatile.Read(ref _closed) == 1;
        public bool Declined => Volatile.Read(ref _declined) == 1;

        internal void MarkDeclined() => Volatile.Write(ref _declined, 1);

        public void Dispose() => Volatile.Write(ref _closed, 1);
    }

    private sealed class Expectation : IDisposable
    {
        private int _closed;

        /// <summary>Whether the scope has been let go, so its watcher can stop.</summary>
        public bool Closed => Volatile.Read(ref _closed) == 1;

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _closed, 1) == 0)
            {
                Interlocked.Decrement(ref _expecting);
            }
        }
    }

    /// <summary>Whether a confirmation standing right now would be one we asked for.</summary>
    private static bool Expecting =>
        Volatile.Read(ref _expecting) > 0 && Environment.TickCount64 <= Volatile.Read(ref _expectingUntil);

    /// <summary>Every visible dialog this process owns.</summary>
    public static DialogRow[] Dialogs()
    {
        var rows = new List<DialogRow>();

        foreach (var dialog in TopLevelDialogs())
        {
            var buttons = new List<string>();
            var buttonIds = new List<int>();
            var said = new List<string>();

            foreach (var child in ChildrenOf(dialog))
            {
                var kind = Win32.ReadClassName(child);

                if (
                    kind.Equals("Button", StringComparison.OrdinalIgnoreCase)
                    && Plain(Win32.ReadWindowTextTimeout(child)) is { Length: > 0 } caption
                    && buttons.Count < 16
                )
                {
                    buttons.Add(caption);
                    buttonIds.Add(Win32.GetDlgCtrlId(child));
                    continue;
                }

                // What the dialog SAYS, not just what it is called. Every VBA compile error wears
                // the same caption - "Microsoft Visual Basic for Applications" - so the caption
                // alone cannot tell "Ambiguous name detected: Recalculate" from anything else,
                // and a harness that only reads captions learns nothing about what went wrong
                // (2026-08-07).
                if (
                    kind.Equals("Static", StringComparison.OrdinalIgnoreCase)
                    && Win32.ReadWindowTextTimeout(child) is { Length: > 0 } line
                    && said.Count < 8
                )
                {
                    said.Add(line.Trim());
                }
            }

            rows.Add(
                new DialogRow(
                    $"0x{dialog:X}",
                    Win32.ReadWindowTextTimeout(dialog),
                    string
                        .Join(" ", said)
                        .Trim(),
                    [.. buttons],
                    Win32.IsWindowEnabled(dialog),
                    [.. buttonIds]
                )
            );
        }

        return [.. rows];
    }

    private static bool IsAcknowledgementButton(string caption, int? controlId) =>
        controlId is IdOk
            or IdClose
            or IdHelp
            or IdContinue
            || Acknowledgements.Contains(caption, StringComparer.OrdinalIgnoreCase);

    private static string? FindButtonByControlId(DialogRow dialog, params int[] ids)
    {
        if (dialog.ButtonIds is not { Length: > 0 } buttonIds)
        {
            return null;
        }

        var count = Math.Min(dialog.Buttons.Length, buttonIds.Length);

        foreach (var targetId in ids)
        {
            for (var i = 0; i < count; i++)
            {
                if (buttonIds[i] == targetId)
                {
                    return dialog.Buttons[i];
                }
            }
        }

        return null;
    }

    /// <summary>
    /// Whether this dialog only reports. Every button an acknowledgement means nothing is being
    /// asked: the thing has already happened, and the dialog is the record of it.
    /// Matches locale-independent Win32 control IDs (IDOK, IDHELP, IDCLOSE, IDCONTINUE) first
    /// so localized dialogs (such as Japanese OK + ヘルプ) are recognized reliably (#528).
    /// </summary>
    public static bool IsNotice(DialogRow dialog)
    {
        if (dialog.Buttons.Length == 0)
        {
            return false;
        }

        for (var i = 0; i < dialog.Buttons.Length; i++)
        {
            int? id = dialog.ButtonIds is not null && i < dialog.ButtonIds.Length ? dialog.ButtonIds[i] : null;

            if (!IsAcknowledgementButton(dialog.Buttons[i], id))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// The button that answers a dialog without deciding anything, or null when every button it
    /// offers commits to something.
    ///
    /// A NOTICE - every button an acknowledgement - is always safe: it is reporting, not asking.
    /// That is the case the old policy missed. It would press only Cancel, Close or No, so a
    /// compile error offering OK and Help matched nothing and stood for six minutes with the host
    /// thread behind it (2026-08-07). A real question is still only ever declined - UNLESS it is
    /// the confirmation of a command this product itself issued a moment ago, which is what
    /// <see cref="ExpectingConfirmation"/> declares.
    ///
    /// That exception exists because declining without it is not neutral either. The immediate
    /// window recovers a stopped project by issuing Reset; Reset asks "proceed anyway?"; this
    /// answered Cancel, so the recovery could never complete, and every later evaluation tried
    /// again until the editor faulted and took Excel with it (issue #6, found by chaos.mjs).
    /// Declining a question nobody here asked is safe. Declining our own is just a way of never
    /// finishing anything.
    /// </summary>
    public static string? SafeAnswerFor(DialogRow dialog)
    {
        if (IsNotice(dialog))
        {
            return FindButtonByControlId(dialog, IdOk)
                ?? dialog.Buttons.FirstOrDefault(button => button.Equals("OK", StringComparison.OrdinalIgnoreCase))
                ?? dialog.Buttons[0];
        }

        if (Expecting)
        {
            if (FindButtonByControlId(dialog, IdOk, IdYes, IdContinue) is { } agreeById)
            {
                return agreeById;
            }

            if (
                Confirmations.FirstOrDefault(
                    button => dialog.Buttons.Contains(button, StringComparer.OrdinalIgnoreCase)
                ) is { } agree
            )
            {
                return agree;
            }
        }

        return FindButtonByControlId(dialog, IdCancel, IdNo, IdClose)
            ?? Declines.FirstOrDefault(button => dialog.Buttons.Contains(button, StringComparer.OrdinalIgnoreCase));
    }

    /// <summary>
    /// Answers a dialog by clicking one of its buttons, matched on its caption without the
    /// ampersand the accelerator uses ("&amp;Cancel" answers to "Cancel"). Posted, not sent,
    /// so a dialog that raises another one cannot hold this thread inside it.
    /// </summary>
    /// <summary>
    /// What this watch last took off the screen, and the tick it did it on.
    ///
    /// Evidence, for callers that have to tell one kind of stop from another and have nothing
    /// else to go on. Empty until something has been answered.
    /// </summary>
    private sealed record AnsweredRecord(string Said, long At);

    private static volatile AnsweredRecord _lastAnswered = new(string.Empty, 0);

    public static (string Said, long At) LastAnswered
    {
        get
        {
            var current = _lastAnswered;
            return (current.Said, current.At);
        }
    }

    /// <summary>Whether this watch answered something matching `phrase` within the last `withinMs`.</summary>
    public static bool AnsweredRecently(string phrase, int withinMs = 15000)
    {
        var current = _lastAnswered;
        return current.At > 0
            && Environment.TickCount64 - current.At <= withinMs
            && current.Said.Contains(phrase, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>What a dialog's static text says, joined - the same reading `Dialogs` reports.</summary>
    private static string Said(nint dialog)
    {
        var said = new List<string>();

        foreach (var child in ChildrenOf(dialog))
        {
            if (
                Win32
                    .ReadClassName(child)
                    .Equals("Static", StringComparison.OrdinalIgnoreCase)
                && Win32.ReadWindowTextTimeout(child) is { Length: > 0 } line
                && said.Count < 8
            )
            {
                said.Add(line.Trim());
            }
        }

        return string
            .Join(" ", said)
            .Trim();
    }

    public static bool Dismiss(string? caption, string button) => DismissMatching(caption, button, null);

    /// <summary>Answer only the observed window, never another dialog with the same caption.</summary>
    public static bool DismissWindow(string window, string button) => DismissMatching(null, button, window);

    private static bool DismissMatching(string? caption, string button, string? window)
    {
        foreach (var dialog in TopLevelDialogs())
        {
            if (window is not null && window != $"0x{dialog:X}")
            {
                continue;
            }

            var title = Win32.ReadWindowTextTimeout(dialog);

            if (caption is { Length: > 0 } && !title.Contains(caption, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            foreach (var child in ChildrenOf(dialog))
            {
                if (
                    !Win32
                        .ReadClassName(child)
                        .Equals("Button", StringComparison.OrdinalIgnoreCase)
                )
                {
                    continue;
                }

                if (Plain(Win32.ReadWindowTextTimeout(child)).Equals(Plain(button), StringComparison.OrdinalIgnoreCase))
                {
                    // WHAT IT SAID, KEPT, and read BEFORE the click - a dismissed dialog cannot
                    // be asked afterwards. Every VBA compile error wears the same caption, so
                    // the caption alone tells a caller nothing; the body is the only thing that
                    // separates "Compile error" from any other box this answers. A test run
                    // stopped behind a compile error and a developer's own breakpoint inside a
                    // test look identical from every other angle, and one of them must never be
                    // cleared (#10).
                    _lastAnswered = new AnsweredRecord(Said(dialog), Environment.TickCount64);
                    Log.Info($"dialog watch: answering \"{title}\" with \"{button}\"");
                    Win32.PostMessage(child, BmClick, 0, 0);
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>The window class a RUNNING form wears - the forms runtime's own frame.</summary>
    private const string RunFormClass = "ThunderDFrame";
    private const int GwlStyle = -16;

    /// <summary>WM_CLOSE: what clicking a form's X posts, QueryClose and all.</summary>
    private const uint WmClose = 0x0010;
    private static long _lastRunningFormSeenAtMs;

    /// <summary>
    /// <see cref="Environment.TickCount64"/> timestamp when a top-level runtime UserForm window
    /// was most recently seen alive, hiding, or closing (#563, #565).
    /// </summary>
    public static long LastRunningFormSeenAt => Volatile.Read(ref _lastRunningFormSeenAtMs);

    /// <summary>Records runtime UserForm activity so background Designer probes stand down during teardown.</summary>
    public static void NoteRunningFormSeen() => Volatile.Write(ref _lastRunningFormSeenAtMs, Environment.TickCount64);

    /// <summary>
    /// True when <paramref name="window"/> is a top-level runtime <c>ThunderDFrame</c> rather than
    /// a child design-time preview hosted inside a VBE <c>DesignerWindow</c>.
    /// </summary>
    public static bool IsTopLevelRuntimeForm(nint window) =>
        window != 0 && (Win32.GetWindowLongPtr(window, GwlStyle) & Win32.WsChild) == 0;

    /// <summary>
    /// The captions of every form RUNNING in this process right now. Off the host thread on
    /// purpose, like everything here: a modally running form holds the host thread inside the
    /// Run command until it closes, and this is the instrument that watches it do so.
    /// </summary>
    public static string[] RunningForms() => [.. TopLevelRunForms().Select(form => Win32.ReadWindowTextTimeout(form))];

    /// <summary>
    /// The window handle of a running form, matched on caption the way the close is, or the
    /// first one standing when no caption is given. Zero when nothing matches.
    ///
    /// What it is FOR: a running form is the only picture of a designer's work that nothing in
    /// the object model can answer for. MSForms draws its controls windowless, so there are no
    /// child handles to enumerate and the designer's own collection describes the STORED form,
    /// not the one on screen. Capturing the window is the only way to check the two agree - and
    /// that is exactly the question F5 raised (the owner, 2026-08-16: "are you checking against
    /// the live form?").
    /// </summary>
    public static nint RunningFormHandle(string? caption)
    {
        foreach (var form in TopLevelRunForms())
        {
            if (
                caption is not { Length: > 0 }
                || Win32
                    .ReadWindowTextTimeout(form)
                    .Contains(caption, StringComparison.OrdinalIgnoreCase)
            )
            {
                NoteRunningFormSeen();
                return form;
            }
        }

        return 0;
    }

    /// <summary>
    /// Closes a running form the way its X would - WM_CLOSE, posted - matched on caption, or
    /// the first one standing when no caption is given. False when nothing matched.
    /// </summary>
    public static bool CloseRunningForm(string? caption)
    {
        foreach (var form in TopLevelRunForms())
        {
            var title = Win32.ReadWindowTextTimeout(form);

            if (caption is { Length: > 0 } && !title.Contains(caption, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            NoteRunningFormSeen();
            Log.Info($"dialog watch: closing the running form \"{title}\"");
            Win32.PostMessage(form, WmClose, 0, 0);
            return true;
        }

        return false;
    }

    /*
     * The enumeration callbacks must be static and unmanaged, so the window each pass
     * collects goes into a static list behind a gate. Collection is the only thing done
     * under it: the callers walk what it returns with nothing held.
     */
    private static readonly Lock Gate = new();
    private static readonly List<nint> Collected = [];

    private static nint[] TopLevelDialogs()
    {
        lock (Gate)
        {
            Collected.Clear();
            Win32.EnumWindows((nint)(delegate* unmanaged<nint, nint, int>)&OnTopLevel, 0);
            return [.. Collected];
        }
    }

    private static nint[] TopLevelRunForms()
    {
        lock (Gate)
        {
            Collected.Clear();
            Win32.EnumWindows((nint)(delegate* unmanaged<nint, nint, int>)&OnTopLevelForm, 0);
            return [.. Collected];
        }
    }

    /// <summary>
    /// True when any visible runtime <c>ThunderDFrame</c> UserForm window belongs to this process
    /// (covering both modal and modeless <c>.Show vbModeless</c> forms, #563, #565). Idle hidden
    /// <c>ThunderDFrame</c> instances left behind in Design Mode after <c>Load</c> or
    /// <c>Me.Hide</c> are ignored here so they do not permanently block UserForm Designer and
    /// Properties access (#632); active mid-macro <c>Load</c>/<c>Hide</c> execution remains
    /// guarded by <c>VBProject.Mode</c>.
    /// </summary>
    public static bool HasAnyRunningForm()
    {
        bool found;

        lock (Gate)
        {
            Collected.Clear();
            Win32.EnumWindows((nint)(delegate* unmanaged<nint, nint, int>)&OnTopLevelFormAny, 0);
            found = Collected.Count > 0;
        }

        if (found)
        {
            NoteRunningFormSeen();
        }

        return found;
    }

    private static nint[] ChildrenOf(nint parent)
    {
        lock (Gate)
        {
            Collected.Clear();
            Win32.EnumChildWindows(parent, (nint)(delegate* unmanaged<nint, nint, int>)&OnChild, 0);
            return [.. Collected];
        }
    }

    [UnmanagedCallersOnly]
    private static int OnTopLevel(nint window, nint parameter)
    {
        try
        {
            uint owner;
            Win32.GetWindowThreadProcessId(window, &owner);

            if (
                window != Editor.CallStackReader.ProbedDialogHandle
                && owner == Win32.GetCurrentProcessId()
                && Win32.IsWindowVisible(window)
                && Win32.ReadClassName(window) == DialogClass
            )
            {
                Collected.Add(window);
            }

            return Collected.Count < 32 ? 1 : 0;
        }

        catch
        {
            return 0;
        }
    }

    [UnmanagedCallersOnly]
    private static int OnTopLevelForm(nint window, nint parameter)
    {
        try
        {
            uint owner;
            Win32.GetWindowThreadProcessId(window, &owner);

            if (
                owner == Win32.GetCurrentProcessId()
                && Win32.IsWindowVisible(window)
                && Win32.ReadClassName(window) == RunFormClass
            )
            {
                Collected.Add(window);
            }

            return Collected.Count < 32 ? 1 : 0;
        }

        catch
        {
            return 0;
        }
    }

    [UnmanagedCallersOnly]
    private static int OnTopLevelFormAny(nint window, nint parameter)
    {
        try
        {
            uint owner;
            Win32.GetWindowThreadProcessId(window, &owner);

            if (
                owner == Win32.GetCurrentProcessId()
                && Win32.IsWindowVisible(window)
                && Win32.ReadClassName(window) == RunFormClass
            )
            {
                Collected.Add(window);
                return 0;
            }

            return 1;
        }

        catch
        {
            return 0;
        }
    }

    [UnmanagedCallersOnly]
    private static int OnChild(nint window, nint parameter)
    {
        try
        {
            Collected.Add(window);
            return Collected.Count < 128 ? 1 : 0;
        }

        catch
        {
            return 0;
        }
    }

    private static string Plain(string text) =>
        text
            .Replace("&", string.Empty, StringComparison.Ordinal)
            .Trim();
}
