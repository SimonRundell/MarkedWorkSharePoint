using System.ComponentModel;

namespace MarkedWorkSharePoint.Models;

public enum DownloadState
{
    NotDownloaded,
    Downloaded,
    ChangedSinceDownload,
    DownloadFailed
}

/// <summary>One row in the results grid: either one file found under a student's Submitted Files tree,
/// or (IsPlaceholder) a stand-in row for a student whose Submitted Files folder has no files at all -
/// a missing submission is exactly the kind of thing this app exists to surface, not hide.</summary>
public class SubmittedFileRecord : INotifyPropertyChanged
{
    public string Student { get; set; } = "";
    public string Assignment { get; set; } = "";
    public string FileName { get; set; } = "";
    public string ServerRelativeUrl { get; set; } = "";
    public DateTime? LastModifiedUtc { get; set; }
    public long SizeBytes { get; set; }

    /// <summary>True for a synthetic "(no files found)" row - not a real file, never selectable/downloadable.</summary>
    [Browsable(false)]
    public bool IsPlaceholder { get; set; }

    private bool _selected;
    /// <summary>Checked in the grid to mark this file for the next "Download selected".</summary>
    public bool Selected
    {
        get => _selected;
        set { if (_selected != value) { _selected = value; OnPropertyChanged(nameof(Selected)); } }
    }

    private DownloadState _status = DownloadState.NotDownloaded;
    /// <summary>Set by ManifestStore.Apply() after each scan, and updated live by DownloadQueue as
    /// downloads complete/fail - not persisted directly (see ManifestEntry, which is).</summary>
    public DownloadState Status
    {
        get => _status;
        set { if (_status != value) { _status = value; OnPropertyChanged(nameof(Status)); OnPropertyChanged(nameof(StatusDisplay)); } }
    }

    public string StatusDisplay => IsPlaceholder ? "" : Status switch
    {
        DownloadState.NotDownloaded => "Not downloaded",
        DownloadState.Downloaded => "Downloaded",
        DownloadState.ChangedSinceDownload => "Changed since download",
        DownloadState.DownloadFailed => "Download failed",
        _ => Status.ToString()
    };

    private bool _marked;
    /// <summary>Teacher's own local "I've dealt with this one" tracking - persisted in the manifest,
    /// never written back to SharePoint (see Services/ManifestStore.cs).</summary>
    public bool Marked
    {
        get => _marked;
        set { if (_marked != value) { _marked = value; OnPropertyChanged(nameof(Marked)); } }
    }

    /// <summary>Full local path of the last successful download, if any. Not shown as its own grid
    /// column - used for "open the downloaded file" and for building the manifest entry.</summary>
    [Browsable(false)]
    public string? LocalPath { get; set; }

    public string SizeDisplay => IsPlaceholder ? "" : FormatSize(SizeBytes);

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
}
