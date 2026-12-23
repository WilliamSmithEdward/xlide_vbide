using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Native Enter blocks on error notices. A short-lived watcher captures and acknowledges them
/// off the host thread, equally for UI and API callers, without ever issuing Reset.
/// </summary>
internal sealed class NativeImmediateErrors : IDisposable
{
    private readonly object _gate = new();
    private readonly HashSet<string> _seen;
    private readonly Timer _timer;
    private readonly bool _autoDismiss;
    private string? _message;
    private bool _sawDialog;
    private bool _closed;

    public NativeImmediateErrors(bool autoDismiss = true)
    {
        _autoDismiss = autoDismiss;
        _seen = DialogWatch
            .Dialogs()
            .Select(dialog => dialog.Window)
            .ToHashSet(StringComparer.Ordinal);
        _timer = new Timer(Poll, null, 25, 25);
    }

    public string? Message
    {
        get
        {
            lock (_gate)
            {
                return _message;
            }
        }
    }

    public bool SawDialog
    {
        get
        {
            lock (_gate)
            {
                return _sawDialog;
            }
        }
    }

    private void Poll(object? state)
    {
        lock (_gate)
        {
            if (_closed)
            {
                return;
            }

            try
            {
                foreach (var dialog in DialogWatch.Dialogs())
                {
                    if (!_seen.Add(dialog.Window))
                    {
                        continue;
                    }

                    _sawDialog = true;

                    if (!DialogWatch.IsNotice(dialog))
                    {
                        continue;
                    }

                    // In interactive UI calls (_autoDismiss == false), leave user MsgBox dialogs
                    // on screen untouched (#490), but still capture and dismiss VBE's own compile
                    // and runtime error notices ("Microsoft Visual Basic...") so expressions like
                    // `? 1/0` or `? ((` report their error inline in the Immediate panel.
                    if (!_autoDismiss && !IsVbeErrorNotice(dialog))
                    {
                        continue;
                    }

                    _message = dialog.Text.Length > 0 ? dialog.Text : dialog.Caption;

                    if (DialogWatch.SafeAnswerFor(dialog) is { } button)
                    {
                        DialogWatch.DismissWindow(dialog.Window, button);
                    }
                }
            }

            catch (Exception ex)
            {
                Log.Info("immediate: native error notice could not be read: " + ex.Message);
            }
        }
    }

    private static bool IsVbeErrorNotice(DialogWatch.DialogRow dialog) =>
        dialog.Caption.Contains("Visual Basic", StringComparison.OrdinalIgnoreCase);

    public void Dispose()
    {
        lock (_gate)
        {
            _closed = true;
        }

        _timer.Dispose();
    }
}
