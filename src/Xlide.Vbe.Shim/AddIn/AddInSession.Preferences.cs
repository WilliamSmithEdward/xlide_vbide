using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;

namespace Xlide.Vbe.Shim.AddIn;

internal sealed partial class AddInSession
{
    private WindowPreferences? _framePreferences;
    private bool _uiStatePresented;
    private string? _cachedOfficeUiLanguage;
    private long _nextOfficeLanguageProbeTick;

    private static string PreferencesDataRoot()
    {
#if DEBUG
        // Live suites share one isolated preference root across their Office processes.
        // Release builds always use the current user's LocalAppData convention.
        if (Environment.GetEnvironmentVariable("XLIDE_TEST_PREFERENCES_ROOT") is { Length: > 0 } root)
            return root;
#endif
        return Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
    }

    private static bool SuppressLanguageWelcome()
    {
#if DEBUG
        if (
            Environment.GetEnvironmentVariable("XLIDE_TEST_SHOW_LANGUAGE_WELCOME") == "1"
            || Environment.GetEnvironmentVariable("XLIDE_TEST_SHOW_WELCOME") == "1"
        )
            return false;

        if (
            Environment.GetEnvironmentVariable("XLIDE_TEST_PREFERENCES_ROOT") is { Length: > 0 }
            || Environment.GetEnvironmentVariable("GITHUB_ACTIONS") == "true"
        )
            return true;
#endif
        return false;
    }

    /// <summary>
    /// Detects the active Office application UI language (`LanguageSettings.LanguageID(2)` where
    /// `msoLanguageIDUI = 2`), falling back to the Windows user display language and `"en-US"`.
    /// </summary>
    private string DetectHostUiLanguage()
    {
#if DEBUG
        if (Environment.GetEnvironmentVariable("XLIDE_TEST_DETECTED_LANGUAGE") is { Length: > 0 } forced)
            return forced.Trim();
#endif
        if (_cachedOfficeUiLanguage is { Length: > 0 } cached)
            return cached;

        var now = Environment.TickCount64;

        if (now >= _nextOfficeLanguageProbeTick && Engine.HostApp.Name is "excel" or "word" or "powerpoint" or "access")
        {
            try
            {
                using var app = Interop.HostApplication.Find(quiet: true);

                if (app is not null && app.GetDispId("LanguageSettings") != Com.DispId.Unknown)
                {
                    using var ls = app.GetObject("LanguageSettings");

                    if (
                        ls is not null
                            && ls.TryGetInt32Indexed("LanguageID", 2, out var officeLcid)
                            && Interop.Win32.LocaleNameFromLcid(officeLcid) is { Length: > 0 } officeLocale
                    )
                    {
                        _cachedOfficeUiLanguage = officeLocale;
                        return officeLocale;
                    }
                }
            }

            catch (Exception ex)
            {
                Log.Verbose($"preferences: Office LanguageSettings probe skipped ({ex.GetType().Name})");
            }

            _nextOfficeLanguageProbeTick = now + 5_000;
        }

        return Interop.Win32.LocaleNameFromLcid(Interop.Win32.GetUserDefaultUiLanguage()) is { Length: > 0 } osLocale
            ? osLocale
            : "en-US";
    }

    private static void ResetUiLayout()
    {
        foreach (var key in new[] { "paneLayout", "sourceControl", "editorGroups", "referencesDialog" })
            UserPreferences.RemoveValue(UserStateStore.UiFile, key);
    }

    private static Dictionary<string, string> LoadUiState()
    {
        var values = new Dictionary<string, string>();

        // The layout keys, snippets (#256), profiler timeout (#541), and inline break values.
        // Non-layout keys ride the same store so ResetUiLayout above leaves them alone.
        foreach (var key in new[]
        {
            "paneLayout", "sourceControl", "editorGroups", "snippets", "referencesDialog", "profilerTimeout",
            "debugInlineValues", "breakpoints"
        })
        {
            try
            {
                if (UserPreferences.ReadValue(UserStateStore.UiFile, key) is { } value)
                    values[key] = value;
            }

            catch (Exception ex)
            {
                Log.Error($"preferences: {key} could not be read", ex);
            }
        }

        return values;
    }

    private void SaveUiState(string key, string json)
    {
        try
        {
            UserPreferences.WriteValue(UserStateStore.UiFile, key, json);
        }

        catch (Exception ex)
        {
            Log.Error($"preferences: {key} could not be saved", ex);
            _editorSurface?.Notify(
                key == "snippets"
                    ? "Your snippets could not be saved. They hold for this session only."
                    : "The layout could not be saved. Your arrangement holds for this session only."
            );
        }
    }
}
