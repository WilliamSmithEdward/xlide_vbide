using System.Runtime.InteropServices;

namespace Xlide.Vbe.Shim.Interop;

/// <summary>
/// The Win32 surface for observing the editor's own windows. The editor raises almost nothing
/// through its object model, so window events are how selection, layout, and lifetime become
/// visible to the add-in.
/// </summary>
internal static unsafe partial class Win32
{
    /// <summary>A top-level window became the foreground window. Outside the object range.</summary>
    public const uint EventSystemForeground = 0x0003;
    public const uint EventObjectCreate = 0x8000;
    public const uint EventObjectDestroy = 0x8001;
    public const uint EventObjectShow = 0x8002;
    public const uint EventObjectHide = 0x8003;
    public const uint EventObjectReorder = 0x8004;
    public const uint EventObjectFocus = 0x8005;
    public const uint EventObjectLocationChange = 0x800B;
    public const uint EventObjectNameChange = 0x800C;

    /// <summary>The event refers to the window itself rather than a child object inside it.</summary>
    public const int ObjIdWindow = 0;

    /// <summary>The event refers to the window's client area (how Win32 delivers EVENT_OBJECT_FOCUS for native panes).</summary>
    public const int ObjIdClient = -4;

    /// <summary>The event refers to the caret. Location changes with this id track the text cursor.</summary>
    public const int ObjIdCaret = -8;

    /// <summary>
    /// Deliver events asynchronously on the hooked thread's message loop. The alternative injects
    /// the callback into the thread that raised the event, which for a host we do not own is a
    /// stability risk with no benefit: we already live on the thread whose events matter.
    /// </summary>
    public const uint WinEventOutOfContext = 0x0000;
    public const uint GaRoot = 2;

    [LibraryImport("user32.dll", SetLastError = true)]
    public static partial nint SetWinEventHook(
        uint eventMin,
        uint eventMax,
        nint moduleHandle,
        nint callback,
        uint processId,
        uint threadId,
        uint flags
    );

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool UnhookWinEvent(nint hook);

    [LibraryImport("user32.dll", EntryPoint = "GetClassNameW")]
    public static partial int GetClassName(nint window, char* buffer, int capacity);

    [LibraryImport("user32.dll")]
    public static partial nint GetAncestor(nint window, uint flags);

    [LibraryImport("user32.dll", SetLastError = true)]
    public static partial uint GetWindowThreadProcessId(nint window, uint* processId);

    [LibraryImport("user32.dll", EntryPoint = "GetWindowTextW")]
    public static partial int GetWindowText(nint window, char* buffer, int capacity);

    /// <summary>
    /// A window's class name, read into a bounded stack buffer. One definition beside the
    /// import it wraps: three files carried their own copy with three capacities and two
    /// empty conventions (the audit's B27). Empty means unreadable as much as unnamed; a
    /// caller that cares about the difference has none to draw on here either way.
    /// </summary>
    public static string ReadClassName(nint window)
    {
        const int capacity = 64;
        var buffer = stackalloc char[capacity];
        var length = GetClassName(window, buffer, capacity);
        return length <= 0 ? string.Empty : new string(buffer, 0, length);
    }

    /// <summary>
    /// A window's text, empty when it has none or will not say. 512 is the reconciled
    /// capacity: the dialog and pane readers asked for 256 while the title-bar reader asked
    /// for 512, and the largest is the one that costs nothing to grant everywhere.
    /// </summary>
    public static string ReadWindowText(nint window)
    {
        const int capacity = 512;
        var buffer = stackalloc char[capacity];
        var length = GetWindowText(window, buffer, capacity);
        return length <= 0 ? string.Empty : new string(buffer, 0, length);
    }

    private const uint WmGetText = 0x000D;
    public const uint SmtoBlock = 0x0001;
    public const uint SmtoAbortIfHung = 0x0002;

    [LibraryImport("user32.dll", EntryPoint = "SendMessageTimeoutW", SetLastError = true)]
    public static partial nint SendMessageTimeout(
        nint window,
        uint message,
        nuint wParam,
        nint lParam,
        uint flags,
        uint timeoutMs,
        out nuint result
    );

    /// <summary>
    /// Reads a window's text with a bounded timeout so a pool thread inspecting same-process
    /// dialogs or forms never blocks indefinitely when the owning STA thread is stuck.
    /// </summary>
    public static string ReadWindowTextTimeout(nint window, uint timeoutMs = 200)
    {
        const int capacity = 512;
        var buffer = stackalloc char[capacity];
        buffer[0] = '\0';

        if (
            SendMessageTimeout(
                window,
                WmGetText,
                capacity,
                (nint)buffer,
                SmtoBlock | SmtoAbortIfHung,
                timeoutMs,
                out var written
            )
            == 0
        )
        {
            return string.Empty;
        }

        var length = (int)Math.Min(written, (nuint)(capacity - 1));
        return length <= 0 ? string.Empty : new string(buffer, 0, length);
    }

    [LibraryImport("user32.dll", EntryPoint = "SetWindowTextW", StringMarshalling = StringMarshalling.Utf16)]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool SetWindowText(nint window, string text);

    /// <summary>IMAGE_ICON, and the flags for reading one out of a file at a given size.</summary>
    public const uint ImageIcon = 1;
    public const uint LrLoadFromFile = 0x0010;

    [LibraryImport("user32.dll", EntryPoint = "LoadImageW", StringMarshalling = StringMarshalling.Utf16)]
    public static partial nint LoadImage(nint instance, string name, uint type, int cx, int cy, uint load);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool DestroyIcon(nint icon);

    /// <summary>SM_CXICON / SM_CYICON / SM_CXSMICON / SM_CYSMICON: the sizes the shell wants for a window's two icons.</summary>
    public const int SmCxIcon = 11;
    public const int SmCyIcon = 12;
    public const int SmCxSmIcon = 49;
    public const int SmCySmIcon = 50;

    [LibraryImport("user32.dll")]
    public static partial int GetSystemMetrics(int index);

    [LibraryImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool GetWindowRect(nint window, Rect* rect);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool IsWindowVisible(nint window);

    /// <summary>
    /// False while an app-modal dialog has disabled the window, which is how a dialog with no
    /// callback still announces itself: the windows it took input from say so.
    /// </summary>
    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool IsWindowEnabled(nint window);

    /// <summary>True once Windows considers the window's owning thread unresponsive (~5s without pumping).</summary>
    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool IsHungAppWindow(nint window);

    /// <summary>Current desktop foreground window handle, safe to query from any thread.</summary>
    [LibraryImport("user32.dll")]
    public static partial nint GetForegroundWindow();

    /// <summary>Window holding keyboard focus on the calling thread, or zero.</summary>
    [LibraryImport("user32.dll")]
    public static partial nint GetFocus();

    /// <summary>Moves thread-local keyboard focus on the calling GUI thread without changing OS foreground.</summary>
    [LibraryImport("user32.dll")]
    public static partial nint SetFocus(nint window);

    /// <summary>True when <paramref name="child"/> is a child or descendant of <paramref name="parent"/>.</summary>
    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool IsChild(nint parent, nint child);

    public const uint GuiInMoveSize = 0x00000002;
    public const uint GuiInMenuMode = 0x00000004;
    public const uint GuiSystemMenuMode = 0x00000008;
    public const uint GuiPopupMenuMode = 0x00000010;

    [StructLayout(LayoutKind.Sequential)]
    public struct GuiThreadInfo
    {
        public uint Size;
        public uint Flags;
        public nint HwndActive;
        public nint HwndFocus;
        public nint HwndCapture;
        public nint HwndMenuOwner;
        public nint HwndMoveSize;
        public nint HwndCaret;
        public Rect Caret;
    }

    [LibraryImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool GetGUIThreadInfo(uint threadId, GuiThreadInfo* info);

    /// <summary>
    /// Enumerates every descendant of a window, not only its immediate children, which is why a
    /// single call over the editor's frame reaches the panes regardless of how deeply the editor
    /// nests them.
    /// </summary>
    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool EnumChildWindows(nint parent, nint callback, nint parameter);

    /// <summary>HWND_TOP. Places a window above its siblings.</summary>
    public const nint HwndTop = 0;
    public const int SwHide = 0;

    /// <summary>SW_SHOWNOACTIVATE. Shows a window without taking focus from whatever has it.</summary>
    public const int SwShowNoActivate = 4;

    /// <summary>WM_GETICON / WM_SETICON, with the icon-size selectors they take.</summary>
    public const uint WmGetIcon = 0x007F;
    public const uint WmSetIcon = 0x0080;
    public const nint IconSmall = 0;
    public const nint IconBig = 1;
    public const nint IconSmall2 = 2;

    /// <summary>GCLP_HICON / GCLP_HICONSM: a window class's icons, the WM_GETICON fallback.</summary>
    public const int GclpHIcon = -14;
    public const int GclpHIconSm = -34;

    /// <summary>
    /// Reads one of a window class's pointer-sized slots. The entry point follows the process's
    /// pointer size, for the reason given on <see cref="SetWindowLongPtr"/>.
    /// </summary>
    public static nint GetClassLongPtr(nint window, int index) =>
        nint.Size == 8 ? GetClassLongPtr64(window, index) : GetClassLong32(window, index);

    [LibraryImport("user32.dll", EntryPoint = "GetClassLongPtrW")]
    private static partial nint GetClassLongPtr64(nint window, int index);

    // A DWORD, which is the width of a pointer in the only process that calls this.
    [LibraryImport("user32.dll", EntryPoint = "GetClassLongW")]
    private static partial nint GetClassLong32(nint window, int index);

    /// <summary>SW_SHOW. Shows a window and activates it.</summary>
    public const int SwShow = 5;

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool ShowWindow(nint window, int command);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool SetForegroundWindow(nint window);

    [LibraryImport("gdi32.dll")]
    public static partial nint CreateRectRgn(int left, int top, int right, int bottom);

    /// <summary>RGN_DIFF: the first region minus the second.</summary>
    public const int RgnDiff = 4;

    [LibraryImport("gdi32.dll")]
    public static partial int CombineRgn(nint destination, nint first, nint second, int mode);

    /// <summary>The window owns the region after a successful call; do not delete it.</summary>
    [LibraryImport("user32.dll")]
    public static partial int SetWindowRgn(nint window, nint region, [MarshalAs(UnmanagedType.Bool)] bool redraw);

    /// <summary>Region complexity answers: 0 none set, 1 empty, 2 simple, 3 complex.</summary>
    [LibraryImport("user32.dll")]
    public static partial int GetWindowRgn(nint window, nint region);

    [LibraryImport("comctl32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool SetWindowSubclass(nint window, nint callback, nuint id, nuint reference);

    [LibraryImport("comctl32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool RemoveWindowSubclass(nint window, nint callback, nuint id);

    [LibraryImport("comctl32.dll")]
    public static partial nint DefSubclassProc(nint window, uint message, nint wParam, nint lParam);

    /// <summary>GWL_EXSTYLE.</summary>
    public const int GwlExStyle = -20;
    public const long WsExLayered = 0x80000;
    public const long WsExTransparent = 0x20;
    public const long WsExNoActivate = 0x8000000;

    /// <summary>LWA_ALPHA.</summary>
    public const uint LwaAlpha = 2;

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool SetLayeredWindowAttributes(nint window, uint colorKey, byte alpha, uint flags);

    /// <summary>Enumerates every top-level window on the desktop; the callback filters.</summary>
    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool EnumWindows(nint callback, nint parameter);

    [LibraryImport("user32.dll", EntryPoint = "SendMessageW")]
    public static partial nint SendMessage(nint window, uint message, nint wParam, nint lParam);
}
