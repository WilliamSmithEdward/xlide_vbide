using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Invisibly probes VBE7's native modal Call Stack dialog (<see cref="VbeCommands.Command.CallStack"/>,
/// Ctrl+L) while execution is paused in Break Mode (#560).
///
/// VBE7's extensibility object model does not expose caller stack frames directly; only the
/// native Call Stack dialog's <c>ListBox</c> lists the full procedure chain, and its <c>Show</c>
/// button is the only way to jump directly to the exact caller line. Using a thread-local
/// <c>WH_CBT</c> hook to park the dialog off-screen at alpha 0 before its first paint, reading
/// its <c>ListBox</c> via <c>LB_GETTEXT</c>, and dismissing (or activating <c>Show</c>) on a
/// 15ms timer lets XLIDE populate and navigate the full call chain across every Office UI
/// language with zero visible dialog flash.
/// </summary>
internal static unsafe partial class CallStackReader
{
    private const int WhCbt = 5;
    private const int HcbtCreateWnd = 3;
    private const int HcbtActivate = 5;
    private const uint WmClose = 0x0010;
    private const uint WmCommand = 0x0111;
    private const uint DmGetDefId = 0x0400;
    private const uint DcHasDefId = 0x534B;
    private const uint LbSetCurSel = 0x0186;
    private const uint LbGetText = 0x0189;
    private const uint LbGetTextLen = 0x018A;
    private const uint LbGetCount = 0x018B;
    private const int LbnSelChange = 1;
    private const int IdOk = 1;
    private const int IdCancel = 2;
    private const int IdHelp = 9;
    private const int GwlStyle = -16;
    private const long BsPushButton = 0x0000;
    private const long BsDefPushButton = 0x0001;
    private const long BsTypeMask = 0x000F;
    private const uint SwpNoSize = 0x0001;
    private const uint SwpNoZOrder = 0x0004;
    private const uint SwpFrameChanged = 0x0020;
    private const int CwUseDefault = unchecked((int)0x80000000);
    private const uint PmRemove = 0x0001;
    private const string DialogClass = "#32770";
    private static bool s_probing;
    private static nint s_cbtHook;
    private static nuint s_timerId;
    private static nint s_dialog;
    private static nint s_dialogParent;
    private static int s_originalX;
    private static int s_originalY;
    private static long s_originalExStyle;
    private static int? s_selectIndex;
    private static bool s_dismissPosted;
    private static long s_dismissPostedAtMs;
    private static bool s_showSucceeded;
    private static bool s_completed;
    private static bool s_abortedNonCallStack;
    private static int s_emptyListTicks;
    private static long s_deadlineMs;
    private static List<string>? s_frames;

    /// <summary>True while an invisible native Call Stack probe is active on the host thread.</summary>
    internal static bool IsProbing => s_probing;

    /// <summary>The HWND of the off-screen Call Stack dialog being probed, or 0 when idle.</summary>
    internal static nint ProbedDialogHandle => s_probing ? s_dialog : 0;

    [StructLayout(LayoutKind.Sequential)]
    private struct CreateStructW
    {
        public nint LpCreateParams;
        public nint HInstance;
        public nint HMenu;
        public nint HwndParent;
        public int Cy;
        public int Cx;
        public int Y;
        public int X;
        public int Style;
        public nint LpszName;
        public nint LpszClass;
        public uint DwExStyle;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct CbtCreateWndW
    {
        public CreateStructW* Lpcs;
        public nint HwndInsertAfter;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Msg
    {
        public nint Hwnd;
        public uint Message;
        public nuint WParam;
        public nint LParam;
        public uint Time;
        public int PtX;
        public int PtY;
        public uint LPrivate;
    }

    private struct ChildScanState
    {
        public nint ListBox;
        public nint ShowButton;
        public nint FallbackShowButton;
        public nint CancelButton;
    }

    /// <summary>
    /// Reads all active stack frames from VBE7's Call Stack dialog (most recent first), or returns
    /// null when VBE7 is not in Break Mode or the dialog could not be probed.
    /// </summary>
    public static string[]? ReadFrames(DispatchObject editor) => RunProbe(editor, selectAndShowIndex: null, out _);

    /// <summary>
    /// Selects <paramref name="frameIndex"/> in VBE7's Call Stack dialog and invokes Show so VBE7
    /// moves its active code pane and caret directly to that frame's exact call site.
    /// </summary>
    public static bool SelectAndShowFrame(DispatchObject editor, int frameIndex, out string[]? frames)
    {
        frames = RunProbe(editor, selectAndShowIndex: frameIndex, out var showed);
        return showed;
    }

    private static string[]? RunProbe(DispatchObject editor, int? selectAndShowIndex, out bool showed)
    {
        showed = false;

        if (s_probing)
        {
            return null;
        }

        s_probing = true;
        s_dialog = 0;
        s_dialogParent = 0;
        s_selectIndex = selectAndShowIndex;
        s_dismissPosted = false;
        s_dismissPostedAtMs = 0;
        s_showSucceeded = false;
        s_completed = false;
        s_abortedNonCallStack = false;
        s_emptyListTicks = 0;
        s_frames = null;
        s_deadlineMs = Environment.TickCount64 + 800;

        var threadId = GetCurrentThreadId();
        var previousFocus = GetFocus();

        try
        {
            delegate* unmanaged[Stdcall]<int, nint, nint, nint> cbtProc = &OnCbtHook;
            s_cbtHook = SetWindowsHookExW(WhCbt, (nint)cbtProc, 0, threadId);

            delegate* unmanaged[Stdcall]<nint, uint, nuint, uint, void> timerProc = &OnProbeTimer;
            s_timerId = Win32.SetTimer(0, 0, 15, (nint)timerProc);

            var outcome = VbeCommands.Execute(editor, VbeCommands.Command.CallStack);

            if (!outcome.Ran)
            {
                return null;
            }

            if (s_dismissPosted && (s_dialog == 0 || !Win32.IsWindow(s_dialog)))
            {
                s_completed = true;
            }

            // If VbeCommands.Execute returned without creating a dialog (for example Break Mode
            // exited mid-command), bound the wait tightly rather than pumping for the full 800ms.
            if (s_dialog == 0 && !s_completed)
            {
                s_deadlineMs = Math.Min(s_deadlineMs, Environment.TickCount64 + 120);
            }

            // If VbeCommands.Execute posted the command instead of running the modal loop inline,
            // pump the host thread briefly so the dialog opens, gets read, and closes cleanly.
            while (!s_completed && !s_abortedNonCallStack && Environment.TickCount64 < s_deadlineMs)
            {
                if (s_dismissPosted && (s_dialog == 0 || !Win32.IsWindow(s_dialog)))
                {
                    s_completed = true;
                    break;
                }

                if (PeekMessageW(out var msg, 0, 0, 0, PmRemove))
                {
                    TranslateMessage(in msg);
                    DispatchMessageW(in msg);
                }

                else
                {
                    Thread.Sleep(5);
                }
            }

            // Drain any remaining close messages for the probed dialog so it is fully gone.
            var closeDeadline = Environment.TickCount64 + 250;

            while (
                s_dialog != 0
                && !s_abortedNonCallStack
                && Win32.IsWindow(s_dialog)
                && Environment.TickCount64 < closeDeadline
            )
            {
                if (PeekMessageW(out var msg, 0, 0, 0, PmRemove))
                {
                    TranslateMessage(in msg);
                    DispatchMessageW(in msg);
                }

                else
                {
                    Thread.Sleep(5);
                }
            }

            if (s_abortedNonCallStack || s_frames is null)
            {
                return null;
            }

            showed = s_showSucceeded;
            return [.. s_frames];
        }

        catch (Exception ex)
        {
            Log.Verbose($"callstack: native probe failed ({ex.GetType().Name}: {ex.Message})");
            return null;
        }

        finally
        {
            if (s_timerId != 0)
            {
                Win32.KillTimer(0, s_timerId);
                s_timerId = 0;
            }

            if (s_cbtHook != 0)
            {
                UnhookWindowsHookEx(s_cbtHook);
                s_cbtHook = 0;
            }

            var showedFrame = s_showSucceeded;
            var abortedDialog = s_abortedNonCallStack;
            s_dialog = 0;
            s_dialogParent = 0;
            s_selectIndex = null;
            s_showSucceeded = false;
            s_probing = false;

            // Only restore the previous focus on read-only or cancelled probes. When Show
            // succeeded, VBE7 just activated the caller's VbaWindow; calling SetFocus on a
            // previous VbaWindow would reactivate the old MDI child and revert ActiveCodePane
            // before OnCallStackFrameSelected reads it (#573).
            if (!showedFrame && !abortedDialog && previousFocus != 0 && Win32.IsWindow(previousFocus))
            {
                SetFocus(previousFocus);
            }
        }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static nint OnCbtHook(int code, nint wParam, nint lParam)
    {
        try
        {
            if (s_probing && code == HcbtCreateWnd && s_dialog == 0 && lParam != 0)
            {
                var cls = Win32.ReadClassName(wParam);

                if (string.Equals(cls, DialogClass, StringComparison.Ordinal))
                {
                    var create = (CbtCreateWndW*)lParam;

                    if (create->Lpcs != null)
                    {
                        s_dialog = wParam;
                        s_dialogParent = create->Lpcs->HwndParent;
                        s_originalX = create->Lpcs->X;
                        s_originalY = create->Lpcs->Y;
                        s_originalExStyle = create->Lpcs->DwExStyle;
                        create->Lpcs->X = -32000;
                        create->Lpcs->Y = -32000;
                        create->Lpcs->DwExStyle |= (uint)(Win32.WsExLayered | Win32.WsExNoActivate);
                    }
                }
            }

            else if (s_probing && code == HcbtActivate && s_dialog != 0 && wParam == s_dialog)
            {
                Win32.SetLayeredWindowAttributes(s_dialog, 0, 0, Win32.LwaAlpha);
            }
        }

        catch
        {
            // Never throw across an unmanaged Win32 hook boundary.
        }

        return CallNextHookEx(s_cbtHook, code, wParam, lParam);
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static void OnProbeTimer(nint hwnd, uint msg, nuint idEvent, uint dwTime)
    {
        try
        {
            if (!s_probing || s_completed || s_abortedNonCallStack)
            {
                return;
            }

            var now = Environment.TickCount64;

            if (s_dismissPosted)
            {
                if (s_dialog == 0 || !Win32.IsWindow(s_dialog))
                {
                    s_completed = true;
                    return;
                }

                // Safety valve: if Show was ignored or BM_CLICK failed to dismiss the modal
                // dialog within 150ms (or past overall deadline), escalate to Cancel + Close so
                // an invisible off-screen modal can never deadlock Excel (#560).
                if (now - s_dismissPostedAtMs >= 150 || now >= s_deadlineMs)
                {
                    s_showSucceeded = false;
                    Win32.PostMessage(s_dialog, WmCommand, IdCancel, 0);
                    Win32.PostMessage(s_dialog, WmClose, 0, 0);

                    if (now >= s_deadlineMs)
                    {
                        s_completed = true;
                    }
                }

                return;
            }

            if (now >= s_deadlineMs)
            {
                if (s_dialog != 0 && Win32.IsWindow(s_dialog))
                {
                    Win32.PostMessage(s_dialog, WmCommand, IdCancel, 0);
                    Win32.PostMessage(s_dialog, WmClose, 0, 0);
                }

                s_completed = true;
                return;
            }

            if (s_dialog == 0 || !Win32.IsWindow(s_dialog))
            {
                return;
            }

            // Ensure the probed dialog stays invisible while we read it.
            var exStyle = Win32.GetWindowLongPtr(s_dialog, Win32.GwlExStyle);

            if ((exStyle & Win32.WsExLayered) == 0)
            {
                Win32.SetWindowLongPtr(s_dialog, Win32.GwlExStyle, (nint)(exStyle | Win32.WsExLayered));
            }

            Win32.SetLayeredWindowAttributes(s_dialog, 0, 0, Win32.LwaAlpha);

            ChildScanState scan = default;
            delegate* unmanaged[Stdcall]<nint, nint, int> enumProc = &OnScanChild;
            Win32.EnumChildWindows(s_dialog, (nint)enumProc, (nint)(&scan));

            if (scan.ListBox == 0)
            {
                // Safety valve: if this #32770 is not the Call Stack dialog (no ListBox child),
                // immediately restore its visibility and position and stand down without closing it.
                s_abortedNonCallStack = true;
                Win32.SetLayeredWindowAttributes(s_dialog, 0, 255, Win32.LwaAlpha);
                Win32.SetWindowLongPtr(s_dialog, Win32.GwlExStyle, (nint)s_originalExStyle);

                var validCoords = s_originalX != CwUseDefault
                    && s_originalY != CwUseDefault
                    && s_originalX > -16000
                    && s_originalY > -16000;
                var restoreX = s_originalX;
                var restoreY = s_originalY;

                if (!validCoords)
                {
                    // Never pass SWP_NOMOVE after parking at (-32000,-32000): compute a visible
                    // position centered over the owner window (or a safe primary-monitor fallback)
                    // so a non-Call-Stack modal dialog can never be stranded off-screen.
                    restoreX = 200;
                    restoreY = 200;

                    Rect ownerRect;

                    if (
                        s_dialogParent != 0
                        && Win32.IsWindow(s_dialogParent)
                        && Win32.GetWindowRect(s_dialogParent, &ownerRect)
                    )
                    {
                        Rect dlgRect;
                        var hasDlgRect = Win32.GetWindowRect(s_dialog, &dlgRect);
                        var dlgW = hasDlgRect ? Math.Max(0, dlgRect.Right - dlgRect.Left) : 0;
                        var dlgH = hasDlgRect ? Math.Max(0, dlgRect.Bottom - dlgRect.Top) : 0;
                        restoreX = ownerRect.Left + Math.Max(40, ((ownerRect.Right - ownerRect.Left) - dlgW) / 2);
                        restoreY = ownerRect.Top + Math.Max(40, ((ownerRect.Bottom - ownerRect.Top) - dlgH) / 2);
                    }
                }

                Win32.SetWindowPos(s_dialog, 0, restoreX, restoreY, 0, 0, SwpNoSize | SwpNoZOrder | SwpFrameChanged);
                return;
            }

            var count = (int)Win32.SendMessage(scan.ListBox, LbGetCount, 0, 0);

            if (count <= 0 && ++s_emptyListTicks < 3)
            {
                // Give WM_INITDIALOG one more tick to finish populating the ListBox.
                return;
            }

            var frames = new List<string>(Math.Max(0, count));

            for (var i = 0; i < count; i++)
            {
                var len = (int)Win32.SendMessage(scan.ListBox, LbGetTextLen, i, 0);

                if (len <= 0 || len > 4096)
                {
                    // Preserve exact 1:1 native ListBox indices even if a row is blank.
                    frames.Add(string.Empty);
                    continue;
                }

                var buffer = new char[len + 1];

                fixed (char* ptr = buffer)
                {
                    var copied = (int)Win32.SendMessage(scan.ListBox, LbGetText, i, (nint)ptr);
                    frames.Add(copied > 0 ? new string(ptr, 0, Math.Min(copied, len)) : string.Empty);
                }
            }

            s_frames = frames;
            s_dismissPosted = true;
            s_dismissPostedAtMs = now;

            if (s_selectIndex is { } targetIndex && targetIndex >= 0 && targetIndex < frames.Count)
            {
                _ = Win32.SendMessage(scan.ListBox, LbSetCurSel, targetIndex, 0);
                var listId = Win32.GetDlgCtrlId(scan.ListBox);
                _ = Win32.SendMessage(s_dialog, WmCommand, (listId & 0xFFFF) | (LbnSelChange << 16), scan.ListBox);

                var showBtn = scan.ShowButton;

                if (showBtn == 0)
                {
                    var defResult = (uint)Win32.SendMessage(s_dialog, DmGetDefId, 0, 0);

                    if ((defResult >> 16) == DcHasDefId)
                    {
                        var defId = (int)(defResult & 0xFFFF);

                        if (defId != IdCancel && defId != IdHelp)
                        {
                            showBtn = GetDlgItem(s_dialog, defId);
                        }
                    }

                    if (showBtn == 0)
                    {
                        showBtn = scan.FallbackShowButton;
                    }
                }

                if (showBtn != 0 && Win32.IsWindowEnabled(showBtn))
                {
                    s_showSucceeded = true;
                    var showId = Win32.GetDlgCtrlId(showBtn);
                    Win32.PostMessage(s_dialog, WmCommand, (nint)(showId & 0xFFFF), showBtn);
                    return;
                }

                // Show is disabled (e.g. non-Basic or protected frame): dismiss cleanly without hanging.
                s_showSucceeded = false;
            }

            if (scan.CancelButton != 0 && Win32.IsWindowEnabled(scan.CancelButton))
            {
                var cancelId = Win32.GetDlgCtrlId(scan.CancelButton);
                Win32.PostMessage(s_dialog, WmCommand, (nint)(cancelId & 0xFFFF), scan.CancelButton);
            }

            else
            {
                Win32.PostMessage(s_dialog, WmCommand, IdCancel, 0);
                Win32.PostMessage(s_dialog, WmClose, 0, 0);
            }
        }

        catch
        {
            s_completed = true;

            if (s_dialog != 0 && Win32.IsWindow(s_dialog))
            {
                Win32.PostMessage(s_dialog, WmClose, 0, 0);
            }
        }
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static int OnScanChild(nint child, nint lParam)
    {
        try
        {
            var scan = (ChildScanState*)lParam;
            var cls = Win32.ReadClassName(child);

            if (string.Equals(cls, "ListBox", StringComparison.OrdinalIgnoreCase))
            {
                scan->ListBox = child;
                return 1;
            }

            if (string.Equals(cls, "Button", StringComparison.OrdinalIgnoreCase))
            {
                var ctrlId = Win32.GetDlgCtrlId(child);

                if (ctrlId == IdCancel)
                {
                    scan->CancelButton = child;
                }

                else if (ctrlId == IdHelp)
                {
                    return 1;
                }

                else if (ctrlId == IdOk)
                {
                    scan->ShowButton = child;
                }

                else if (scan->ShowButton == 0)
                {
                    var style = (long)Win32.GetWindowLongPtr(child, GwlStyle);
                    var btnType = style & BsTypeMask;

                    if (btnType == BsDefPushButton)
                    {
                        scan->ShowButton = child;
                    }

                    else if (btnType == BsPushButton && scan->FallbackShowButton == 0)
                    {
                        scan->FallbackShowButton = child;
                    }
                }
            }
        }

        catch
        {
            // Keep scanning sibling controls.
        }

        return 1;
    }

    [LibraryImport("kernel32.dll")]
    private static partial uint GetCurrentThreadId();

    [LibraryImport("user32.dll")]
    private static partial nint GetFocus();

    [LibraryImport("user32.dll")]
    private static partial nint GetDlgItem(nint hDlg, int nIDDlgItem);

    [LibraryImport("user32.dll")]
    private static partial nint SetFocus(nint hWnd);

    [LibraryImport("user32.dll", SetLastError = true)]
    private static partial nint SetWindowsHookExW(int idHook, nint lpfn, nint hMod, uint dwThreadId);

    [LibraryImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool UnhookWindowsHookEx(nint hhk);

    [LibraryImport("user32.dll")]
    private static partial nint CallNextHookEx(nint hhk, int nCode, nint wParam, nint lParam);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool PeekMessageW(
        out Msg lpMsg,
        nint hWnd,
        uint wMsgFilterMin,
        uint wMsgFilterMax,
        uint wRemoveMsg
    );

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool TranslateMessage(in Msg lpMsg);

    [LibraryImport("user32.dll")]
    private static partial nint DispatchMessageW(in Msg lpMsg);
}
