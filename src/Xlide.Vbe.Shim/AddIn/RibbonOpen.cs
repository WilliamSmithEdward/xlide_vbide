namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// The ribbon button's request, held until the VBE's add-in can act on it.
///
/// The two add-ins share this library and this process, and nothing else: Excel loads one at its
/// own start, the VBE the other when it comes up. A click that has to bring the VBE up first
/// cannot be answered in the click, because the session builds the way onto its thread (the
/// surface) only once the editor's frame exists. So the click leaves this, and the session takes
/// it when its surface is up. Host thread only: both add-ins live on Excel's one STA thread.
/// </summary>
internal static class RibbonOpen
{
    private static bool _pending;
    private static bool _hideEditor;

    /// <summary>Asks for xlide; <paramref name="hideEditor"/> when the VBE was shown only to bring it up.</summary>
    public static void Request(bool hideEditor)
    {
        _pending = true;
        _hideEditor |= hideEditor;
    }

    /// <summary>Takes a waiting request: true once per click.</summary>
    public static bool TryTake(out bool hideEditor)
    {
        hideEditor = _hideEditor;
        if (!_pending)
        {
            return false;
        }

        _pending = false;
        _hideEditor = false;
        return true;
    }
}
