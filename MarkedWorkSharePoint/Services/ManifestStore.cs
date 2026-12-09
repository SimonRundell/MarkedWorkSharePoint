using System.Text.Json;
using MarkedWorkSharePoint.Models;

namespace MarkedWorkSharePoint.Services;

/// <summary>
/// Loads/saves the local manifest of files ever downloaded (and/or marked) for one class, keyed by
/// ServerRelativeUrl, at "{DownloadRoot}\{ClassName}\.manifest.json". Never written back to
/// SharePoint - this is purely the teacher's own local record of download/marking progress, so it
/// survives app restarts and repeated rescans close to a deadline.
/// </summary>
public class ManifestStore
{
    private readonly string _path;
    private readonly Dictionary<string, ManifestEntry> _entries;

    public ManifestStore(string downloadRoot, string className)
    {
        var classDir = Path.Combine(downloadRoot, SanitizePathSegment(className));
        Directory.CreateDirectory(classDir);
        _path = Path.Combine(classDir, ".manifest.json");
        _entries = Load();
    }

    public ManifestEntry? Find(string serverRelativeUrl) =>
        _entries.TryGetValue(serverRelativeUrl, out var e) ? e : null;

    public void Upsert(ManifestEntry entry)
    {
        _entries[entry.ServerRelativeUrl] = entry;
        Save();
    }

    public void SetMarked(string serverRelativeUrl, bool marked)
    {
        if (_entries.TryGetValue(serverRelativeUrl, out var e) && e.Marked != marked)
        {
            e.Marked = marked;
            Save();
        }
    }

    /// <summary>
    /// Applies this manifest's known download/marked state onto a freshly-scanned set of records -
    /// compares each file's current SharePoint size/modified-time against what was recorded at the
    /// time it was last downloaded, to distinguish "still the same submission" (Downloaded) from
    /// "resubmitted since we last fetched it" (ChangedSinceDownload). A file never seen before is
    /// NotDownloaded. Placeholder "(no files found)" rows are left alone.
    /// </summary>
    public void Apply(IEnumerable<SubmittedFileRecord> records)
    {
        foreach (var r in records)
        {
            if (r.IsPlaceholder) continue;

            var entry = Find(r.ServerRelativeUrl);
            if (entry == null)
            {
                r.Status = DownloadState.NotDownloaded;
                r.Marked = false;
                r.LocalPath = null;
                continue;
            }

            r.Marked = entry.Marked;
            r.LocalPath = entry.LocalPath;

            var unchanged = entry.SharePointSizeBytes == r.SizeBytes &&
                             entry.SharePointLastModifiedUtc == (r.LastModifiedUtc ?? DateTime.MinValue);
            r.Status = unchanged ? DownloadState.Downloaded : DownloadState.ChangedSinceDownload;
        }
    }

    private Dictionary<string, ManifestEntry> Load()
    {
        if (!File.Exists(_path)) return new();
        try
        {
            var json = File.ReadAllText(_path);
            var list = JsonSerializer.Deserialize<List<ManifestEntry>>(json) ?? new();
            return list.ToDictionary(e => e.ServerRelativeUrl);
        }
        catch
        {
            // A corrupt manifest shouldn't crash the app - worst case, previously-downloaded files
            // simply show as "Not downloaded" again and get re-fetched.
            return new();
        }
    }

    private void Save()
    {
        var json = JsonSerializer.Serialize(_entries.Values.ToList(), new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(_path, json);
    }

    /// <summary>Replaces characters that are valid in a SharePoint folder/file name but not in a Windows
    /// path (and trims trailing whitespace/dots, which Windows also rejects) with an underscore.</summary>
    public static string SanitizePathSegment(string segment)
    {
        var invalid = Path.GetInvalidFileNameChars();
        var cleaned = new string(segment.Select(c => invalid.Contains(c) ? '_' : c).ToArray());
        return cleaned.TrimEnd('.', ' ');
    }
}
