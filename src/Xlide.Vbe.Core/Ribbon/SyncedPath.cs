namespace Xlide.Vbe.Core.Ribbon;

/// <summary>
/// The file on this PC behind a workbook that Excel names by its web address.
///
/// A workbook opened from OneDrive or SharePoint answers FullName with an https:// URL, even
/// though OneDrive keeps it in a folder here and Excel reads it from there. Anything that must
/// touch the FILE - the custom UI is in the file and nowhere else - needs the folder. OneDrive
/// lists each place it syncs under HKCU\Software\SyncEngines\Providers\OneDrive: a UrlNamespace,
/// the web address the place starts at, and a MountPoint, the folder it is kept in.
/// </summary>
public static class SyncedPath
{
    /// <summary>
    /// The local file a web address names, through the first sync root whose address it starts
    /// with; the path itself when it is not a web address; null when no root holds it.
    /// </summary>
    /// <param name="fullName">What Excel answers for FullName.</param>
    /// <param name="roots">Each sync root as (UrlNamespace, MountPoint).</param>
    public static string? ToLocal(string? fullName, IEnumerable<(string UrlNamespace, string MountPoint)> roots)
    {
        if (string.IsNullOrWhiteSpace(fullName))
        {
            return null;
        }

        if (!fullName.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
            && !fullName.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
        {
            return fullName;
        }

        // The longest root first, so a library inside a site wins over the site.
        foreach (var (url, mount) in roots
                     .Where(root => !string.IsNullOrWhiteSpace(root.UrlNamespace) && !string.IsNullOrWhiteSpace(root.MountPoint))
                     .OrderByDescending(root => root.UrlNamespace.Length))
        {
            var prefix = url.EndsWith('/') ? url : url + "/";
            if (!fullName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
                && !string.Equals(fullName.TrimEnd('/'), prefix.TrimEnd('/'), StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var rest = fullName.Length > prefix.Length ? fullName[prefix.Length..] : string.Empty;
            var segments = rest.Split('/', StringSplitOptions.RemoveEmptyEntries).Select(Uri.UnescapeDataString).ToArray();
            if (segments.Any(segment => segment is "." or ".." || segment.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0))
            {
                return null;
            }

            return Path.Combine([mount, .. segments]);
        }

        return null;
    }
}
