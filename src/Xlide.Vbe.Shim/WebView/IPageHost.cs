using Xlide.Vbe.Core.Hosting;

namespace Xlide.Vbe.Shim.WebView;

/// <summary>
/// Whatever is showing the editor page right now, as the editor surface talks to it.
///
/// Two things answer to this. <see cref="WebView2Surface"/> is the page in a browser inside the
/// editor's own frame, which is how xlide has always run. <see cref="Standalone.RemotePage"/> is
/// the same page in xlide.exe's own window, reached over a pipe (docs/standalone-window.md). The
/// surface does not care which: the page speaks the same messages either way, and every one of
/// them is one string of JSON in each direction.
///
/// Everything here runs on the host thread, as everything on the surface does.
/// </summary>
internal interface IPageHost : IDisposable
{
    /// <summary>Which surface this is, as the message tap names it.</summary>
    string DebugName { get; set; }

    /// <summary>Raised on the host thread with each message the page sends.</summary>
    Action<string>? MessageReceived { get; set; }

    /// <summary>Sends one message to the page. False when it could not be sent.</summary>
    bool PostMessage(string json);

    /// <summary>Gives the page keyboard focus, where that means anything.</summary>
    void Focus();

    /// <summary>Makes the page visible once it has said it is ready.</summary>
    void Reveal();

    /// <summary>Sizes the page to its window, where the surface decides the size.</summary>
    void SetBounds(PixelRect bounds);

    /// <summary>Scales the whole page: the interface text size.</summary>
    void SetZoomFactor(double factor);
}
