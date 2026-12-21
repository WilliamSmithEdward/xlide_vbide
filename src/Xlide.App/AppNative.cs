using System.Runtime.InteropServices;

namespace Xlide.App;

/// <summary>Win32 MSG. Layout matches exactly; passed by pointer to the message loop.</summary>
[StructLayout(LayoutKind.Sequential)]
internal struct Msg
{
    public nint Window;
    public uint Message;
    public nint WParam;
    public nint LParam;
    public uint Time;
    public int X;
    public int Y;
    public uint Private;
}

/// <summary>
/// What a top-level application needs that an add-in never did: its own message loop, its own
/// icon, and a way to say something in a box. Everything else comes from the shim's bindings.
/// </summary>
internal static unsafe partial class AppNative
{
    public const uint WmDestroy = 0x0002;
    public const uint WmSetFocus = 0x0007;
    public const uint WmClose = 0x0010;
    public const uint WmActivate = 0x0006;
    public const uint WmDpiChanged = 0x02E0;

    public const int CwUseDefault = unchecked((int)0x80000000);
    public const int SwShowNormal = 1;
    public const int SwRestore = 9;

    public const uint ImageIcon = 1;
    public const uint LrLoadFromFile = 0x0010;
    public const uint LrDefaultSize = 0x0040;

    public const uint MbOk = 0x0;
    public const uint MbIconInformation = 0x40;
    public const uint MbIconWarning = 0x30;

    /// <summary>DWMWA_USE_IMMERSIVE_DARK_MODE: a dark caption to sit above a dark page.</summary>
    public const uint DwmUseImmersiveDarkMode = 20;

    [LibraryImport("user32.dll", EntryPoint = "GetMessageW")]
    public static partial int GetMessage(Msg* message, nint window, uint min, uint max);

    [LibraryImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static partial bool TranslateMessage(Msg* message);

    [LibraryImport("user32.dll", EntryPoint = "DispatchMessageW")]
    public static partial nint DispatchMessage(Msg* message);

    [LibraryImport("user32.dll")]
    public static partial void PostQuitMessage(int exitCode);

    [LibraryImport("user32.dll", SetLastError = true, EntryPoint = "LoadImageW", StringMarshalling = StringMarshalling.Utf16)]
    public static partial nint LoadImage(nint instance, string name, uint type, int width, int height, uint flags);

    [LibraryImport("user32.dll", EntryPoint = "MessageBoxW", StringMarshalling = StringMarshalling.Utf16)]
    public static partial int MessageBox(nint owner, string text, string caption, uint type);

    [LibraryImport("user32.dll")]
    public static partial nint GetForegroundWindow();
}
