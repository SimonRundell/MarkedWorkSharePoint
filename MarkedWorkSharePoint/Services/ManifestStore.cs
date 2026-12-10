using System.Text.Json;
using MarkedWorkSharePoint.Models;

namespace MarkedWorkSharePoint.Services;

/// <summary>
/// Loads/saves the local manifest of files ever downloaded, and assignment folders ever marked, for one
/// class, at "{DownloadRoot}\{ClassName}\.manifest.json". Never written back to SharePoint - this is
/// purely the teacher's own local record of download/marking progress, so it survives app restarts and
/// repeated rescans close to a deadline. Two things are tracked at different granularity: each actual
/// file (keyed by its own ServerRelativeUrl, for resubmission detection), and each assignment folder's
/// Marked flag (keyed by the folder's ServerRelativeUrl, since marking acts on the whole submission).
/// </summary>
public class ManifestStore
{
    private readonly string _path;
    private readonly Dictionary<string, ManifestEntry> _files;
    private readonly Dictionary<string, bool> _folderMarks;

    public ManifestStore(string downloadRoot, string className)
    {
        var classDir = Path.Combine(downloadRoot, SanitizePathSegment(className));
        Directory.CreateDirectory(classDir);
        _path = Path.Combine(classDir, ".manifest.json");
        (_files, _folderMarks) = Load();
    }

    public ManifestEntry? FindFile(string serverRelativeUrl) =>
        _files.TryGetValue(serverRelativeUrl, out var e) ? e : null;

    public void UpsertFile(ManifestEntry entry)
    {
        _files[entry.ServerRelativeUrl] = entry;
        Save();
    }

    public void SetFolderMarked(string folderServerRelativeUrl, bool marked)
    {
        if (_folderMarks.TryGetValue(folderServerRelativeUrl, out var current) && current == marked) return;
        _folderMarks[folderServerRelativeUrl] = marked;
        Save();
    }

    /// <summary>
    /// Applies this manifest's known download/marked state onto a freshly-scanned set of folder
    /// records - each file's current SharePoint size/modified-time is compared against what was
    /// recorded at the time it was last downloaded, to distinguish "still the same submission"
    /// (Downloaded) from "resubmitted since we last fetched it" (ChangedSinceDownload); a file never
    /// seen before is NotDownloaded. The folder's Marked flag comes from the folder's own key.
    /// Placeholder "(no files found)" rows are left alone.
    /// </summary>
    public void Apply(IEnumerable<SubmittedFolderRecord> records)
    {
        foreach (var r in records)
        {
            if (r.IsPlaceholder) continue;

            r.Marked = _folderMarks.TryGetValue(r.ServerRelativeUrl, out var marked) && marked;

            string? downloadedInto = null;
            foreach (var f in r.Files)
            {
                var entry = FindFile(f.ServerRelativeUrl);
                if (entry == null)
                {
                    f.Status = DownloadState.NotDownloaded;
                    f.LocalPath = null;
                    continue;
                }

                f.LocalPath = entry.LocalPath;
                downloadedInto ??= Path.GetDirectoryName(entry.LocalPath);

                var unchanged = entry.SharePointSizeBytes == f.SizeBytes &&
                                 entry.SharePointLastModifiedUtc == (f.LastModifiedUtc ?? DateTime.MinValue);
                f.Status = unchanged ? DownloadState.Downloaded : DownloadState.ChangedSinceDownload;
            }

            r.LocalFolderPath = downloadedInto;
        }
    }

    private (Dictionary<string, ManifestEntry>, Dictionary<string, bool>) Load()
    {
        if (!File.Exists(_path)) return (new(), new());
        try
        {
            var json = File.ReadAllText(_path);
            var data = JsonSerializer.Deserialize<ManifestData>(json) ?? new();
            return (data.Files.ToDictionary(e => e.ServerRelativeUrl),
                    data.Folders.ToDictionary(f => f.ServerRelativeUrl, f => f.Marked));
        }
        catch
        {
            // A corrupt or old-format manifest shouldn't crash the app - worst case, previously-
            // downloaded files simply show as "Not downloaded" again and get re-fetched.
            return (new(), new());
        }
    }

    private void Save()
    {
        var data = new ManifestData
        {
            Files = _files.Values.ToList(),
            Folders = _folderMarks.Select(kv => new ManifestFolderMark { ServerRelativeUrl = kv.Key, Marked = kv.Value }).ToList()
        };
        var json = JsonSerializer.Serialize(data, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(_path, json);
    }

    private class ManifestData
    {
        public List<ManifestEntry> Files { get; set; } = new();
        public List<ManifestFolderMark> Folders { get; set; } = new();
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
