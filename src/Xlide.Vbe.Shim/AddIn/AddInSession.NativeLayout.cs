using System.Diagnostics;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;

namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// The native editor's own arrangement, remembered before this session hides it and put back
/// when the session stops (#191).
///
/// The surface replaces the Project Explorer, Properties and Immediate windows and every
/// toolbar, so a session hides them. The editor saves whatever it is showing when Office
/// closes, which used to be nothing: turning the add-in off, or removing it, left an editor
/// with no windows and no toolbars, and each had to be brought back by hand.
/// </summary>
internal sealed partial class AddInSession
{
    private const string NativeLayoutKey = "nativeLayout";

    /// <summary>vbext_wt_MainWindow: the frame a docked window is linked into.</summary>
    private const int MainWindowType = 12;

    /// <summary>What this session hid, and so what it owes back. Null until it has read it.</summary>
    private NativeLayout? _nativeLayout;

    /// <summary>
    /// Reads what the editor is showing and writes down what this session must put back.
    /// BEFORE anything is hidden, and only once per session: a second reading would be of this
    /// session's own hiding.
    ///
    /// Written to disk here rather than at the stop, because a session that is killed never
    /// stops, and the next one then finds the editor empty with no way to tell why.
    /// </summary>
    private void RememberNativeLayout()
    {
        if (_nativeLayout is not null)
        {
            return;
        }

        try
        {
            var observed = ObserveNativeLayout();

            NativeLayout? remembered = null;

            try
            {
                remembered = NativeLayout.Parse(UserPreferences.ReadValue(UserStateStore.UiFile, NativeLayoutKey));
            }

            catch (Exception ex)
            {
                Log.Info(
                    $"native layout: the record could not be read ({ex.GetType().Name}); starting from the editor"
                );
            }

            _nativeLayout = NativeLayout.Begin(remembered, observed, EarlierVersionRan());

            // A Toolbox put down before this session read anything (the boot sweep, an earlier
            // session in this process) is owed back too, and one put down later says so.
            if (NativeToolbox.WasPutDown)
            {
                _nativeLayout = _nativeLayout.WithWindow(NativeLayout.Toolbox);
            }

            NativeToolbox.PutDown = NoteToolboxPutDown;
            UserPreferences.WriteValue(UserStateStore.UiFile, NativeLayoutKey, _nativeLayout.ToJson());

            Log.Info(
                "native layout: remembered windows ["
                    + string.Join(",", _nativeLayout.Windows)
                    + "], toolbars ["
                    + string.Join(",", _nativeLayout.Toolbars)
                    + "]"
                    + (remembered is null
                        ? " (no record before)"
                        : remembered.Restored ? "" : " (kept from a session that did not stop)")
            );
        }

        catch (Exception ex)
        {
            Log.Error("native layout: the editor's arrangement could not be remembered", ex);
        }
    }

    /// <summary>
    /// The Toolbox was put down mid-session. It is not visible at start unless a designer has
    /// the focus, so the reading at start cannot see it; the put-down itself is the evidence.
    /// </summary>
    private void NoteToolboxPutDown()
    {
        if (_nativeLayout is not { } layout || layout.Windows.Contains(NativeLayout.Toolbox))
        {
            return;
        }

        _nativeLayout = layout.WithWindow(NativeLayout.Toolbox);

        try
        {
            UserPreferences.WriteValue(UserStateStore.UiFile, NativeLayoutKey, _nativeLayout.ToJson());
            Log.Info("native layout: the Toolbox was put down, and is remembered with the rest");
        }

        catch (Exception ex)
        {
            Log.Error("native layout: the Toolbox could not be added to the record", ex);
        }
    }

    /// <summary>
    /// Whether a version of this add-in has run for this user before this process began: any of
    /// its preference files older than the process. A session writes those files itself, so
    /// only an older one says anything.
    /// </summary>
    private static bool EarlierVersionRan()
    {
        try
        {
            using var process = Process.GetCurrentProcess();
            var began = process.StartTime.ToUniversalTime();

            foreach (var document in new[]
            {
                UserStateStore.SettingsFile, UserStateStore.UiFile, UserStateStore.SyncFile
            })
            {
                var path = UserPreferences.PathFor(document);

                if (File.Exists(path) && File.GetLastWriteTimeUtc(path) < began)
                {
                    return true;
                }
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"native layout: could not tell whether an earlier version ran ({ex.GetType().Name})");
        }

        return false;
    }

    /// <summary>The windows and toolbars the editor is showing now, of the ones a session hides.</summary>
    private NativeLayout ObserveNativeLayout()
    {
        var shown = new List<int>();
        var docked = new List<int>();
        var toolbars = new List<string>();

        using (var windows = _editor.GetObject("Windows"))
        {
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);
                var type = window?.GetInt32("Type") ?? -1;

                // The Object Browser (2) is left out on purpose: a remembered one came back
                // blank at start-up, which is why it is put away in the first place.
                if (
                    window is null
                        || type is not (WatchWindowType
                            or LocalsWindowType
                            or 5
                            or NativeLayout.ProjectExplorer
                            or NativeLayout.Properties
                            or NativeLayout.Toolbox)
                        || shown.Contains(type)
                        || !window.GetBool("Visible")
                )
                {
                    continue;
                }

                shown.Add(type);

                if (IsDockedInMainWindow(window))
                {
                    docked.Add(type);
                }
            }
        }

        using (var bars = _editor.GetObject("CommandBars"))
        {
            const int menuBarType = 1;
            const int popup = 5;

            var count = bars?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var bar = bars!.GetItem(i);

                if (
                    bar is null
                        || !bar.GetBool("Visible")
                        || bar.GetInt32("Type") == menuBarType
                        || bar.GetInt32("Position") == popup
                )
                {
                    continue;
                }

                if (bar.GetString("Name") is { Length: > 0 } name)
                {
                    toolbars.Add(name);
                }
            }
        }

        return new NativeLayout([.. shown], [.. docked], [.. toolbars], Restored: false);
    }

    private static bool IsDockedInMainWindow(DispatchObject window)
    {
        try
        {
            using var frame = window.GetObject("LinkedWindowFrame");
            return frame is not null && frame.GetInt32("Type") == MainWindowType;
        }

        catch (Exception)
        {
            // A floating window has no frame to ask, and some hosts answer that with an error.
            return false;
        }
    }

    /// <summary>
    /// Puts back what <see cref="RememberNativeLayout"/> wrote down, and marks the record
    /// restored. Called from Stop, after the ghost palettes have been given back: a host that is
    /// shutting down saves its arrangement AFTER it tells its add-ins, so what is showing when
    /// this returns is what the editor opens with next time, with or without this add-in.
    /// </summary>
    private void RestoreNativeLayout()
    {
        if (_nativeLayout is not { } layout)
        {
            return;
        }

        _nativeLayout = null;
        NativeToolbox.PutDown = null;
        var restored = true;

        try
        {
            using var windows = _editor.GetObject("Windows");
            using var mainWindow = _editor.GetObject("MainWindow");
            var count = windows?.GetInt32("Count") ?? 0;
            var done = new HashSet<int>();

            for (var i = 1; i <= count; i++)
            {
                try
                {
                    using var window = windows!.GetItem(i);
                    var type = window?.GetInt32("Type") ?? -1;

                    if (window is null || !layout.Windows.Contains(type) || !done.Add(type))
                    {
                        continue;
                    }

                    // Only the two this session floated can have lost their dock; the others were
                    // hidden in place and come back where they were.
                    if (type is WatchWindowType or LocalsWindowType && layout.Docked.Contains(type))
                    {
                        try
                        {
                            using var linked = mainWindow?.GetObject("LinkedWindows");
                            linked?.InvokeWithObject("Add", window);
                        }

                        catch (Exception ex)
                        {
                            Log.Info(
                                $"native layout: window type {type} would not dock again ({ex.GetType().Name}); it stays floating"
                            );
                        }
                    }

                    window.SetBool("Visible", true);
                }

                catch (Exception ex)
                {
                    Log.Info($"native layout: window {i} could not be shown again ({ex.GetType().Name}); continuing");
                }
            }

            Log.Info(
                $"native layout: showed windows [{string.Join(",", done)}] of [{string.Join(",", layout.Windows)}]"
            );
        }

        catch (Exception ex)
        {
            restored = false;
            Log.Error("native layout: the editor's windows could not be shown again", ex);
        }

        try
        {
            using var bars = _editor.GetObject("CommandBars");

            foreach (var name in layout.Toolbars)
            {
                try
                {
                    using var bar = bars?.GetItem(name);
                    bar?.SetBool("Visible", true);
                }

                catch (Exception ex)
                {
                    // A bar that has gone since (a custom one, deleted) is not a failed restore.
                    Log.Info($"native layout: the '{name}' toolbar could not be shown ({ex.GetType().Name})");
                }
            }

            Log.Info($"native layout: showed toolbars [{string.Join(",", layout.Toolbars)}]");
        }

        catch (Exception ex)
        {
            restored = false;
            Log.Error("native layout: the editor's toolbars could not be shown again", ex);
        }

        try
        {
            UserPreferences.WriteValue(
                UserStateStore.UiFile,
                NativeLayoutKey,
                (layout with { Restored = restored }).ToJson()
            );
        }

        catch (Exception ex)
        {
            Log.Error("native layout: the record could not be marked restored", ex);
        }
    }
}
