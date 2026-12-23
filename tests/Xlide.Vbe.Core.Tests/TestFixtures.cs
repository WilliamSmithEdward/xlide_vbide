using System;
using System.IO;

namespace Xlide.Vbe.Core.Tests;

/// <summary>Shared repository-root and generated fixture lookup for Core unit tests.</summary>
internal static class TestFixtures
{
    public static string? RepoRoot()
    {
        var here = AppContext.BaseDirectory;

        for (var up = 0; up < 8 && here is not null; up++)
        {
            if (File.Exists(Path.Combine(here, "xlide_vbide.slnx")))
            {
                return here;
            }

            here = Path.GetDirectoryName(here);
        }

        return null;
    }

    public static string? TryFind(string fileName)
    {
        if (RepoRoot() is not { } root)
        {
            return null;
        }

        var fixture = Path.Combine(root, "artifacts", "fixtures", fileName);
        return File.Exists(fixture) ? fixture : null;
    }
}
