namespace MarkedWorkSharePoint.Models;

/// <summary>One actual file inside an assignment folder. Not a grid row on its own - SubmittedFolderRecord
/// (one per assignment folder) is; a folder's aggregate Status/Size/Modified, and the manifest's per-file
/// resubmission detection, are built from these.</summary>
public class SubmittedFileEntry
{
    public string FileName { get; set; } = "";
    public string ServerRelativeUrl { get; set; } = "";
    public DateTime? LastModifiedUtc { get; set; }
    public long SizeBytes { get; set; }

    public DownloadState Status { get; set; } = DownloadState.NotDownloaded;

    /// <summary>Full local path of this file's last successful download, if any.</summary>
    public string? LocalPath { get; set; }
}
