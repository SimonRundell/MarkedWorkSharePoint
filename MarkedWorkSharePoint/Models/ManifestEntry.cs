namespace MarkedWorkSharePoint.Models;

/// <summary>One persisted record of a file that has been downloaded at least once, keyed by its
/// ServerRelativeUrl. Lives in a per-class JSON file written by Services/ManifestStore.cs - never sent
/// back to SharePoint, this is purely the teacher's own local record of download progress.</summary>
public class ManifestEntry
{
    public string ServerRelativeUrl { get; set; } = "";
    public string LocalPath { get; set; } = "";
    public DateTime DownloadedAtUtc { get; set; }

    /// <summary>SharePoint's Length/TimeLastModified for this file AT THE TIME IT WAS DOWNLOADED - compared
    /// against the current scan's values to detect a resubmission (see ManifestStore.Apply).</summary>
    public DateTime SharePointLastModifiedUtc { get; set; }
    public long SharePointSizeBytes { get; set; }
}

/// <summary>One persisted "Marked" flag for a whole assignment folder, keyed by the folder's own
/// ServerRelativeUrl - marking happens at the folder/submission level now, not per file within it.</summary>
public class ManifestFolderMark
{
    public string ServerRelativeUrl { get; set; } = "";
    public bool Marked { get; set; }
}
