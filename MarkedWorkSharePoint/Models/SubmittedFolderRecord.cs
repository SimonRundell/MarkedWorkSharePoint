using System.ComponentModel;

namespace MarkedWorkSharePoint.Models;

/// <summary>One row in the results grid: every file found inside one assignment folder for one student.
/// A submission is a folder, not a single file - an essay plus images, a deck plus a zipped asset pack -
/// so selecting and downloading acts on the whole folder at once, never on one file within it. IsPlaceholder
/// marks a stand-in row for a student with no assignment folders at all, or an assignment folder that's
/// empty - a missing submission is exactly the kind of thing this app exists to surface, not hide.</summary>
public class SubmittedFolderRecord : INotifyPropertyChanged
{
    public string Student { get; set; } = "";
    public string Assignment { get; set; } = "";

    /// <summary>The assignment folder itself - used as the manifest key for the folder-level Marked flag.</summary>
    public string ServerRelativeUrl { get; set; } = "";

    public List<SubmittedFileEntry> Files { get; set; } = new();

    [Browsable(false)]
    public bool IsPlaceholder { get; set; }

    private bool _selected;
    /// <summary>Checked in the grid to mark this folder's files for the next "Download selected".</summary>
    public bool Selected
    {
        get => _selected;
        set { if (_selected != value) { _selected = value; OnPropertyChanged(nameof(Selected)); } }
    }

    public DateTime? LastModifiedUtc => Files.Count == 0 ? null : Files.Max(f => f.LastModifiedUtc);

    public long SizeBytes => Files.Sum(f => f.SizeBytes);
    public string SizeDisplay => IsPlaceholder ? "" : FormatSize(SizeBytes);

    public string FileCountDisplay => IsPlaceholder ? "(no files found)" : Files.Count == 1 ? "1 file" : $"{Files.Count} files";

    /// <summary>Assignment, or - for the whole-student placeholder (no assignment folders at all) -
    /// an explanatory label, so an empty-looking row reads as "nothing here" rather than a rendering
    /// glitch. The raw Assignment property (blank for that case) is still what filtering/sorting use.</summary>
    public string AssignmentDisplay => IsPlaceholder && Assignment.Length == 0 ? "(no assignment folders found)" : Assignment;

    /// <summary>Worst-case status across every file in the folder: a failed download or a resubmission
    /// needs attention first; "Partially downloaded" means some but not all of the folder's files have
    /// been fetched yet.</summary>
    public DownloadState Status
    {
        get
        {
            if (IsPlaceholder || Files.Count == 0) return DownloadState.NotDownloaded;
            if (Files.Any(f => f.Status == DownloadState.DownloadFailed)) return DownloadState.DownloadFailed;
            if (Files.Any(f => f.Status == DownloadState.ChangedSinceDownload)) return DownloadState.ChangedSinceDownload;
            if (Files.All(f => f.Status == DownloadState.Downloaded)) return DownloadState.Downloaded;
            if (Files.All(f => f.Status == DownloadState.NotDownloaded)) return DownloadState.NotDownloaded;
            return DownloadState.PartiallyDownloaded;
        }
    }

    public string StatusDisplay => IsPlaceholder ? "" : Status switch
    {
        DownloadState.NotDownloaded => "Not downloaded",
        DownloadState.PartiallyDownloaded => "Partially downloaded",
        DownloadState.Downloaded => "Downloaded",
        DownloadState.ChangedSinceDownload => "Changed since download",
        DownloadState.DownloadFailed => "Download failed",
        _ => Status.ToString()
    };

    private bool _marked;
    /// <summary>Teacher's own local "I've dealt with this one" tracking for the whole folder - persisted
    /// in the manifest, never written back to SharePoint (see Services/ManifestStore.cs).</summary>
    public bool Marked
    {
        get => _marked;
        set { if (_marked != value) { _marked = value; OnPropertyChanged(nameof(Marked)); } }
    }

    /// <summary>Local folder this assignment's files were downloaded into, if any - used for
    /// double-click-to-open. Not its own grid column.</summary>
    [Browsable(false)]
    public string? LocalFolderPath { get; set; }

    private static string FormatSize(long bytes)
    {
        string[] units = { "B", "KB", "MB", "GB" };
        double size = bytes;
        var unit = 0;
        while (size >= 1024 && unit < units.Length - 1)
        {
            size /= 1024;
            unit++;
        }
        return unit == 0 ? $"{bytes} B" : $"{size:F1} {units[unit]}";
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    private void OnPropertyChanged(string name) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));

    /// <summary>Called by DownloadQueue after a file's Status/LocalPath changes, since Status/StatusDisplay/
    /// SizeDisplay here are computed from Files rather than backed by their own fields.</summary>
    public void NotifyFilesChanged()
    {
        OnPropertyChanged(nameof(Status));
        OnPropertyChanged(nameof(StatusDisplay));
        OnPropertyChanged(nameof(SizeDisplay));
    }
}
