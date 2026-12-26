using System;
using System.IO;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Vba;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class HostLocalizerTests
{
    [Fact]
    public void EnglishReturnsFallbackWithoutTouchingDisk()
    {
        var localizer = new HostLocalizer(null);

        Assert.Equal(
            "Export Mod1",
            localizer.Format("en", "ui.vbide.native.dialog.exportModule", "Export {name}", ("name", "Mod1"))
        );
    }

    [Fact]
    public void LoadsLocalizedStringsAndInterpolatesPlaceholders()
    {
        var dir = Path.Combine(Path.GetTempPath(), $"xlide-hostloc-{Guid.NewGuid():N}");

        try
        {
            var localesDir = Path.Combine(dir, "ui", "editor", "dist", "locales");
            Directory.CreateDirectory(localesDir);
            File.WriteAllText(
                Path.Combine(localesDir, "ui.ja.json"),
                """{"ui.vbide.native.returnToXlide":"XLIDE に戻る","ui.vbide.native.dialog.exportModule":"{name} をエクスポート"}"""
            );
            File.WriteAllText(
                Path.Combine(localesDir, "ui.de.json"),
                """{"ui.vbide.native.returnToXlide":"Zurück zu XLIDE"}"""
            );

            var localizer = new HostLocalizer(dir);

            Assert.Equal("XLIDE に戻る", localizer.Format("ja", "ui.vbide.native.returnToXlide", "Return to XLIDE"));
            Assert.Equal(
                "Mod1 をエクスポート",
                localizer.Format("ja", "ui.vbide.native.dialog.exportModule", "Export {name}", ("name", "Mod1"))
            );
            // Language switch reloads cache cleanly.
            Assert.Equal("Zurück zu XLIDE", localizer.Format("de", "ui.vbide.native.returnToXlide", "Return to XLIDE"));
            // Missing key falls back to English with placeholder substitution.
            Assert.Equal(
                "Export Mod2",
                localizer.Format("de", "ui.vbide.native.dialog.exportModule", "Export {name}", ("name", "Mod2"))
            );
            // Invalid path-traversal language tag is rejected safely.
            Assert.Equal(
                "Return to XLIDE",
                localizer.Format("../ja", "ui.vbide.native.returnToXlide", "Return to XLIDE")
            );
        }

        finally
        {
            try
            {
                Directory.Delete(dir, recursive: true);
            }

            catch { }
        }
    }

    [Theory]
    [InlineData("ar", true)]
    [InlineData("arz", true)]
    [InlineData("he", true)]
    [InlineData("ur", true)]
    [InlineData("en", false)]
    [InlineData("ja", false)]
    [InlineData("de", false)]
    public void IdentifiesRtlLocales(string language, bool expected) =>
        Assert.Equal(expected, HostLocalizer.IsRtl(language));

    [Fact]
    public void FormatForAnsiKeepsRepresentableTranslationsAndFallsBackWhenCodePageWouldCorrupt()
    {
        var dir = Path.Combine(Path.GetTempPath(), $"xlide-hostloc-ansi-{Guid.NewGuid():N}");

        try
        {
            var localesDir = Path.Combine(dir, "ui", "editor", "dist", "locales");
            Directory.CreateDirectory(localesDir);
            File.WriteAllText(
                Path.Combine(localesDir, "ui.de.json"),
                """{"ui.vbide.native.mode.design":"Entwurf","ui.vbide.native.mode.break":"Unterbrochen"}"""
            );
            File.WriteAllText(
                Path.Combine(localesDir, "ui.ja.json"),
                """{"ui.vbide.native.mode.design":"デザイン","ui.vbide.native.mode.break":"中断"}"""
            );
            File.WriteAllText(
                Path.Combine(localesDir, "ui.ar.json"),
                """{"ui.vbide.native.mode.design":"تصميم","ui.vbide.native.mode.break":"توقف مؤقت"}"""
            );

            var localizer = new HostLocalizer(dir);
            var cp1252 = AnsiText.For(1252);
            var cp932 = AnsiText.For(932);
            var cp1256 = AnsiText.For(1256);
            var utf8 = AnsiText.For(65001);

            // CP1252 Windows keeps Western European translations and avoids ???? for non-Latin scripts.
            Assert.Equal("Entwurf", localizer.FormatForAnsi("de", "ui.vbide.native.mode.design", "design", cp1252));
            Assert.Equal("design", localizer.FormatForAnsi("ja", "ui.vbide.native.mode.design", "design", cp1252));
            Assert.Equal("design", localizer.FormatForAnsi("ar", "ui.vbide.native.mode.design", "design", cp1252));

            // Matching regional code pages (Japanese CP932, Arabic CP1256) and UTF-8 beta render natively.
            Assert.Equal("デザイン", localizer.FormatForAnsi("ja", "ui.vbide.native.mode.design", "design", cp932));
            Assert.Equal("中断", localizer.FormatForAnsi("ja", "ui.vbide.native.mode.break", "break", cp932));
            Assert.Equal("تصميم", localizer.FormatForAnsi("ar", "ui.vbide.native.mode.design", "design", cp1256));
            Assert.Equal("デザイン", localizer.FormatForAnsi("ja", "ui.vbide.native.mode.design", "design", utf8));
            Assert.Equal("تصميم", localizer.FormatForAnsi("ar", "ui.vbide.native.mode.design", "design", utf8));
        }

        finally
        {
            try
            {
                Directory.Delete(dir, recursive: true);
            }

            catch { }
        }
    }
}
