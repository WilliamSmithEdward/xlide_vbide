using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Thread-local <c>WH_GETMESSAGE</c> hook on VBE7's UI thread that intercepts <c>WM_KEYDOWN</c>
/// messages targeting the covered native VBE frame, a covered child pane (<c>VbaWindow</c>,
/// <c>MDIClient</c>), or an off-screen ghost palette BEFORE VBE7's <c>TranslateAccelerator</c> or
/// <c>VbaWindow</c> can open a broken native Find/Replace dialog or mutate hidden code (#687).
///
/// Strictly scoped to the calling thread (<c>hMod = 0</c>, no DLL injection), exits in a few
/// instructions for non-keyboard messages and all WebView2 child HWNDs, and must be disposed
/// before library unload just like <see cref="FrameSubclass"/> and <see cref="WindowEventHook"/>.
/// </summary>
internal sealed unsafe partial class NativeKeyGuardHook : IDisposable
{
    private const int WhGetMessage = 3;
    private const nint PmRemove = 1;
    private const uint WmKeyDown = 0x0100;
    private static NativeKeyGuardHook? _current;
    private readonly Func<nint, uint, nint, bool> _onKeyDown;
    private nint _hook;

    private NativeKeyGuardHook(Func<nint, uint, nint, bool> onKeyDown) => _onKeyDown = onKeyDown;

    public static NativeKeyGuardHook? Install(Func<nint, uint, nint, bool> onKeyDown)
    {
        ArgumentNullException.ThrowIfNull(onKeyDown);

        if (_current is not null)
        {
            Log.Warn("key guard: already installed, refusing a second");
            return null;
        }

        var guard = new NativeKeyGuardHook(onKeyDown);
        _current = guard;

        delegate* unmanaged[Stdcall]<int, nint, nint, nint> proc = &OnGetMessage;
        var threadId = GetCurrentThreadId();
        var hook = SetWindowsHookExW(WhGetMessage, (nint)proc, 0, threadId);

        if (hook == 0)
        {
            Log.Warn($"key guard: WH_GETMESSAGE could not be installed, error {Marshal.GetLastWin32Error()}");
            _current = null;
            return null;
        }

        guard._hook = hook;
        Log.Info($"key guard: installed on UI thread {threadId}");
        return guard;
    }

    [UnmanagedCallersOnly(CallConvs = [typeof(CallConvStdcall)])]
    private static nint OnGetMessage(int code, nint wParam, nint lParam)
    {
        var current = _current;
        var hook = current is not null ? current._hook : 0;

        if (code >= 0 && wParam == PmRemove && lParam != 0 && current is not null)
        {
            var msg = (Msg*)lParam;

            if (msg->Message == WmKeyDown)
            {
                try
                {
                    if (current._onKeyDown(msg->Hwnd, (uint)msg->WParam, msg->LParam))
                    {
                        // Neutralize before TranslateAccelerator / TranslateMessage / DispatchMessage.
                        msg->Message = 0;
                        msg->WParam = 0;
                        msg->LParam = 0;
                    }
                }

                catch (Exception ex)
                {
                    Log.Error("key guard: callback failed", ex);
                }
            }
        }

        return CallNextHookEx(hook, code, wParam, lParam);
    }

    public void Dispose()
    {
        var hook = _hook;
        _hook = 0;

        if (hook != 0)
        {
            _ = UnhookWindowsHookEx(hook);
            Log.Info("key guard: removed");
        }

        if (ReferenceEquals(_current, this))
        {
            _current = null;
        }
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
    }

    [LibraryImport("kernel32.dll")]
    private static partial uint GetCurrentThreadId();

    [LibraryImport("user32.dll", SetLastError = true)]
    private static partial nint SetWindowsHookExW(int idHook, nint lpfn, nint hMod, uint dwThreadId);

    [LibraryImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static partial bool UnhookWindowsHookEx(nint hhk);

    [LibraryImport("user32.dll")]
    private static partial nint CallNextHookEx(nint hhk, int nCode, nint wParam, nint lParam);
}
