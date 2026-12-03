namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Whether this process has put the native form designer's Toolbox away, and who wants to hear
/// when it does (#191).
///
/// The Toolbox is put down from three places that know nothing of the session: the designer
/// reader, the window tracker's sweep at start-up, and the window event that shows it. The
/// session is what remembers the native editor's arrangement and puts it back, and it cannot
/// read this one at start: the editor shows the Toolbox only while a designer has the focus.
/// So each put-down says so here, on the host thread like everything else that touches the
/// editor's windows.
/// </summary>
internal static class NativeToolbox
{
    /// <summary>True once anything in this process has put the Toolbox down.</summary>
    public static bool WasPutDown { get; private set; }

    /// <summary>The running session's interest, or null between sessions.</summary>
    public static Action? PutDown { get; set; }

    public static void NotePutDown()
    {
        WasPutDown = true;
        PutDown?.Invoke();
    }
}
