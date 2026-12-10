namespace MarkedWorkSharePoint.Models;

public enum DownloadState
{
    NotDownloaded,
    PartiallyDownloaded,
    Downloaded,
    ChangedSinceDownload,
    DownloadFailed
}
