using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.Json;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Lightweight, Native AOT-safe localizer for Win32 host chrome (window title mode tags,
/// NativeReturnBanner, and OS file/folder pickers) that reads the exact same shipped
/// <c>ui.&lt;lang&gt;.json</c> packs used by the WebView2 UI.
/// </summary>
public sealed class HostLocalizer
{
    private readonly string? _baseDirectory;
    private readonly object _gate = new();
    private string _loadedLanguage = "en";
    private Dictionary<string, string>? _catalog;

    public HostLocalizer(string? baseDirectory) => _baseDirectory = baseDirectory;

    /// <summary>True for right-to-left UI locales supported by XLIDE.</summary>
    public static bool IsRtl(string? language) => Normalize(language) is "ar" or "arz" or "he" or "ur";

    /// <summary>
    /// Resolves <paramref name="key"/> for <paramref name="language"/>, substituting
    /// <c>{name}</c> placeholders and falling back to <paramref name="englishFallback"/>.
    /// </summary>
    public string Format(
        string? language,
        string key,
        string englishFallback,
        params (string Name, string Value)[] replacements
    ) => ApplyReplacements(Resolve(language, key) ?? englishFallback, replacements);

    /// <summary>
    /// Resolves <paramref name="key"/> for an ANSI Win32 window (such as VBE7's main frame
    /// <c>wndclass_desked_gsk</c>). Keeps the localized string whenever every rune round-trips
    /// through <paramref name="ansi"/>, and falls back cleanly to <paramref name="englishFallback"/>
    /// instead of letting Windows replace non-ANSI scripts with literal <c>????</c>.
    /// </summary>
    public string FormatForAnsi(
        string? language,
        string key,
        string englishFallback,
        Encoding ansi,
        params (string Name, string Value)[] replacements
    )
    {
        var localized = Format(language, key, englishFallback, replacements);

        if (ModuleText.FirstUnrepresentableCharacter(localized, ansi) is null)
        {
            return localized;
        }

        return ApplyReplacements(englishFallback, replacements);
    }

    private static string ApplyReplacements(string template, (string Name, string Value)[] replacements)
    {
        if (replacements.Length == 0)
        {
            return template;
        }

        var result = template;

        for (var i = 0; i < replacements.Length; i++)
        {
            var (name, value) = replacements[i];
            result = result.Replace("{" + name + "}", value, StringComparison.Ordinal);
        }

        return result;
    }

    private string? Resolve(string? language, string key)
    {
        var lang = Normalize(language);

        if (lang == "en" || string.IsNullOrEmpty(_baseDirectory))
        {
            return null;
        }

        Dictionary<string, string>? catalog;

        lock (_gate)
        {
            if (!string.Equals(_loadedLanguage, lang, StringComparison.Ordinal))
            {
                _loadedLanguage = lang;
                _catalog = LoadCatalog(_baseDirectory, lang);
            }

            catalog = _catalog;
        }

        return catalog is not null && catalog.TryGetValue(key, out var value) && value.Length > 0 ? value : null;
    }

    private static string Normalize(string? language)
    {
        if (string.IsNullOrWhiteSpace(language))
        {
            return "en";
        }

        var clean = language
            .Trim()
            .ToLowerInvariant()
            .Replace('_', '-');

        if (clean.Length == 0)
        {
            return "en";
        }

        if (
            clean == "zh-hans"
            || clean.StartsWith("zh-hans-", StringComparison.Ordinal)
            || clean.StartsWith("zh-cn", StringComparison.Ordinal)
            || clean.StartsWith("zh-sg", StringComparison.Ordinal)
        )
        {
            return "zh-cn";
        }

        if (
            clean == "zh-hant"
            || clean.StartsWith("zh-hant-", StringComparison.Ordinal)
            || clean.StartsWith("zh-tw", StringComparison.Ordinal)
            || clean.StartsWith("zh-hk", StringComparison.Ordinal)
            || clean.StartsWith("zh-mo", StringComparison.Ordinal)
        )
        {
            return "zh-tw";
        }

        if (
            clean == "ar-eg"
            || clean.StartsWith("ar-eg-", StringComparison.Ordinal)
            || clean.StartsWith("arz-", StringComparison.Ordinal)
        )
        {
            return "arz";
        }

        if (clean == "pt" || clean.StartsWith("pt-", StringComparison.Ordinal))
        {
            return "pt-br";
        }

        if (clean == "iw" || clean.StartsWith("iw-", StringComparison.Ordinal))
        {
            return "he";
        }

        if (clean == "in" || clean.StartsWith("in-", StringComparison.Ordinal))
        {
            return "id";
        }

        if (clean == "zh")
        {
            return "zh-cn";
        }

        var dash = clean.IndexOf('-');

        if (dash > 0)
        {
            var primary = clean[..dash];

            if (primary == "zh")
            {
                return "zh-cn";
            }

            if (!IsSupportedLanguage(clean))
            {
                return primary;
            }
        }

        return clean;
    }

    private static bool IsSupportedLanguage(string code)
    {
        for (var i = 0; i < ProductSettings.SupportedLanguages.Count; i++)
        {
            if (string.Equals(ProductSettings.SupportedLanguages[i], code, StringComparison.Ordinal))
            {
                return true;
            }
        }

        return false;
    }

    private static Dictionary<string, string>? LoadCatalog(string baseDirectory, string lang)
    {
        // Guard against unexpected path segments if a hand-edited setting passes arbitrary text.
        for (
            var i = 0;
            i < lang.Length;
            i++
        )
        {
            var ch = lang[i];

            if (!((ch >= 'a' && ch <= 'z') || ch == '-'))
            {
                return null;
            }
        }

        var fileName = $"ui.{lang}.json";
        var candidates = new[]
        {
            Path.Combine(baseDirectory, "ui", "editor", "dist", "locales", fileName),
            Path.Combine(baseDirectory, "locales", fileName)
        };

        foreach (var path in candidates)
        {
            if (!File.Exists(path))
            {
                continue;
            }

            try
            {
                using var stream = File.OpenRead(path);
                using var doc = JsonDocument.Parse(stream);

                if (doc.RootElement.ValueKind != JsonValueKind.Object)
                {
                    return null;
                }

                var map = new Dictionary<string, string>(StringComparer.Ordinal);

                foreach (var prop in doc.RootElement.EnumerateObject())
                {
                    if (prop.Value.ValueKind == JsonValueKind.String)
                    {
                        map[prop.Name] = prop.Value.GetString() ?? string.Empty;
                    }
                }

                return map;
            }

            catch
            {
                return null;
            }
        }

        return null;
    }
}
