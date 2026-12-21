using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.App;

/// <summary>
/// xlide.exe: the editor in its own window, attached to the add-in in a running Office session.
///
///     xlide.exe              the newest Office session with xlide loaded
///     xlide.exe --pid 1234   that Office process
///
/// See docs/standalone-window.md.
/// </summary>
internal static unsafe class Program
{
    private const uint ApartmentThreaded = 0x2;

    [STAThread]
    private static int Main(string[] args)
    {
        // The same log the add-in writes, in the same folder, named for this process.
        Log.Initialize();

        // The browser needs a single-threaded apartment on the thread that owns it. STAThread
        // asks for one; saying it again costs nothing and the answer is worth a log line.
        var apartment = Win32.CoInitializeEx(0, ApartmentThreaded);
        Log.Info($"xlide.exe starting (apartment 0x{apartment:X8}), args '{string.Join(' ', args)}'");

        var sessions = OfficeSessions.Find();
        var session = OfficeSessions.Pick(sessions, args);
        if (session is null)
        {
            Say(sessions.Count == 0
                ? "No Office application with xlide is running.\n\nStart Excel, Word, PowerPoint or Access, "
                    + "open the Visual Basic Editor once (Alt+F11), then open xlide again."
                : "That Office process is not running xlide.");
            return 1;
        }

        var pipe = OfficeSessions.Connect(session, out var refusal);
        if (pipe is null)
        {
            Say(refusal ?? "Could not connect.");
            return 1;
        }

        var window = StandaloneWindow.Open(session, pipe);
        if (window is null)
        {
            pipe.Dispose();
            Say("The xlide window could not be created. The log in %LOCALAPPDATA%\\xlide has the details.");
            return 1;
        }

        Msg message;
        while (AppNative.GetMessage(&message, 0, 0, 0) > 0)
        {
            AppNative.TranslateMessage(&message);
            AppNative.DispatchMessage(&message);
        }

        window.Dispose();
        Log.Info("xlide.exe exiting");
        return 0;
    }

    private static void Say(string text) =>
        AppNative.MessageBox(0, text, "xlide", AppNative.MbOk | AppNative.MbIconInformation);
}
