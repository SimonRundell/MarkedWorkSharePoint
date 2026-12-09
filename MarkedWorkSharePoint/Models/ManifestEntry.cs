namespace MarkedWorkSharePoint.Models;

/// <summary>One persisted record of a file that has been downloaded (and/or marked) at least once,
/// keyed by ServerRelativeUrl. Lives in a per-class JSON file written by Services/ManifestStore.cs -
/// never sent back to SharePoint, this is purely the teacher's own local record of progress.</summary>
public class ManifestEntry
{
    public string ServerRelativeUrl { get; set; } = "";
    public string LocalPath { get; set; } = "";
    public DateTime DownloadedAtUtc { get; set; }

    /// <summary>SharePoint's Length/TimeLastModified for this file AT THE TIME IT WAS DOWNLOADED - compared
    /// against the current scan's values to detect a resubmission (see ManifestStore.Apply).</summary>
    public DateTime SharePointLastModifiedUtc { get; set; }
    public long SharePointSizeBytes { get; set; }

    public bool Marked { get; set; }
}
