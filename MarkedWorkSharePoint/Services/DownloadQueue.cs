using MarkedWorkSharePoint.Config;
using MarkedWorkSharePoint.Models;

namespace MarkedWorkSharePoint.Services;

public class DownloadProgressEventArgs : EventArgs
{
    public int Done { get; init; }
    public int Total { get; init; }
    public string CurrentFileName { get; init; } = "";
}

/// <summary>
/// Orchestrates downloading a selected set of SubmittedFileRecords one at a time, via
/// SharePointClient.DownloadFileAsync - the exact same serial, throttled discipline as every other
/// request this app makes. One file failing never aborts the rest of the queue: it's logged, the row's
/// Status flips to DownloadFailed, and the queue moves on, so a single locked/missing file doesn't cost
/// the whole batch.
/// </summary>
public class DownloadQueue
{
    private readonly SharePointClient _client;
    private readonly AppConfig _config;
    private readonly ManifestStore _manifest;
    private readonly Action<string> _log;

    public event EventHandler<DownloadProgressEventArgs>? Progress;

    public DownloadQueue(SharePointClient client, AppConfig config, ManifestStore manifest, Action<string> log)
    {
        _client = client;
        _config = config;
        _manifest = manifest;
        _log = log;
    }

    public async Task<(int Succeeded, int Failed, int Skipped)> RunAsync(IReadOnlyList<SubmittedFileRecord> files, CancellationToken ct)
    {
        var succeeded = 0;
        var failed = 0;
        var skipped = 0;

        for (var i = 0; i < files.Count; i++)
        {
            ct.ThrowIfCancellationRequested();
            var record = files[i];
            Progress?.Invoke(this, new DownloadProgressEventArgs { Done = i, Total = files.Count, CurrentFileName = $"{record.Student} - {record.FileName}" });

            if (_config.SkipUnchangedOnDownload && record.Status == DownloadState.Downloaded)
            {
                _log($"Skipping '{record.Student}/{record.Assignment}/{record.FileName}' - already downloaded and unchanged.");
                skipped++;
                continue;
            }

            var localPath = BuildLocalPath(record);
            try
            {
                await _client.DownloadFileAsync(_config.BaseSiteUrl, record.ServerRelativeUrl, localPath, ct);

                _manifest.Upsert(new ManifestEntry
                {
                    ServerRelativeUrl = record.ServerRelativeUrl,
                    LocalPath = localPath,
                    DownloadedAtUtc = DateTime.UtcNow,
                    SharePointLastModifiedUtc = record.LastModifiedUtc ?? DateTime.MinValue,
                    SharePointSizeBytes = record.SizeBytes,
                    Marked = record.Marked
                });

                record.LocalPath = localPath;
                record.Status = DownloadState.Downloaded;
                succeeded++;
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                _log($"ERROR downloading '{record.Student}/{record.Assignment}/{record.FileName}': {ex.Message}");
                record.Status = DownloadState.DownloadFailed;
                failed++;
            }
        }

        Progress?.Invoke(this, new DownloadProgressEventArgs { Done = files.Count, Total = files.Count, CurrentFileName = "" });
        return (succeeded, failed, skipped);
    }

    /// <summary>Mirrors the SharePoint structure locally: {DownloadRoot}\{ClassName}\{Student}\{Assignment}\{file},
    /// with each segment sanitised for Windows path-legal characters - see ManifestStore.SanitizePathSegment.
    /// The original filename itself is preserved exactly (markers/rubrics may reference it).</summary>
    private string BuildLocalPath(SubmittedFileRecord record)
    {
        var className = ManifestStore.SanitizePathSegment(_config.SelectedClassName);
        var student = ManifestStore.SanitizePathSegment(record.Student);
        var assignment = ManifestStore.SanitizePathSegment(record.Assignment);
        var dir = Path.Combine(_config.DownloadRoot, className, student, assignment);
        return Path.Combine(dir, record.FileName);
    }
}
