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
/// Orchestrates downloading every file in a selected set of assignment folders, one file at a time, via
/// SharePointClient.DownloadFileAsync - the exact same serial, throttled discipline as every other
/// request this app makes. Selection happens at the folder level, but throttling, skip-unchanged, and
/// manifest tracking all still operate per actual file, so a folder with nine unchanged files and one
/// resubmission only re-fetches the one that changed. One file failing never aborts the rest of the
/// queue: it's logged, that file's status flips to DownloadFailed (which bubbles up into its folder's
/// aggregate status), and the queue moves on, so a single locked/missing file doesn't cost the whole batch.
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

    public async Task<(int Succeeded, int Failed, int Skipped)> RunAsync(IReadOnlyList<SubmittedFolderRecord> folders, CancellationToken ct)
    {
        var succeeded = 0;
        var failed = 0;
        var skipped = 0;

        var work = folders.SelectMany(folder => folder.Files.Select(file => (Folder: folder, File: file))).ToList();

        for (var i = 0; i < work.Count; i++)
        {
            ct.ThrowIfCancellationRequested();
            var (folder, file) = work[i];
            Progress?.Invoke(this, new DownloadProgressEventArgs { Done = i, Total = work.Count, CurrentFileName = $"{folder.Student} - {folder.Assignment} - {file.FileName}" });

            if (_config.SkipUnchangedOnDownload && file.Status == DownloadState.Downloaded)
            {
                _log($"Skipping '{folder.Student}/{folder.Assignment}/{file.FileName}' - already downloaded and unchanged.");
                skipped++;
                continue;
            }

            var localPath = BuildLocalPath(folder, file);
            try
            {
                await _client.DownloadFileAsync(_config.BaseSiteUrl, file.ServerRelativeUrl, localPath, ct);

                _manifest.UpsertFile(new ManifestEntry
                {
                    ServerRelativeUrl = file.ServerRelativeUrl,
                    LocalPath = localPath,
                    DownloadedAtUtc = DateTime.UtcNow,
                    SharePointLastModifiedUtc = file.LastModifiedUtc ?? DateTime.MinValue,
                    SharePointSizeBytes = file.SizeBytes
                });

                file.LocalPath = localPath;
                file.Status = DownloadState.Downloaded;
                folder.LocalFolderPath = Path.GetDirectoryName(localPath);
                succeeded++;
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                _log($"ERROR downloading '{folder.Student}/{folder.Assignment}/{file.FileName}': {ex.Message}");
                file.Status = DownloadState.DownloadFailed;
                failed++;
            }

            folder.NotifyFilesChanged();
        }

        Progress?.Invoke(this, new DownloadProgressEventArgs { Done = work.Count, Total = work.Count, CurrentFileName = "" });
        return (succeeded, failed, skipped);
    }

    /// <summary>Mirrors the SharePoint structure locally: {DownloadRoot}\{ClassName}\{Student}\{Assignment}\{file},
    /// with each segment sanitised for Windows path-legal characters - see ManifestStore.SanitizePathSegment.
    /// The original filename itself is preserved exactly (markers/rubrics may reference it).</summary>
    private string BuildLocalPath(SubmittedFolderRecord folder, SubmittedFileEntry file)
    {
        var className = ManifestStore.SanitizePathSegment(_config.SelectedClassName);
        var student = ManifestStore.SanitizePathSegment(folder.Student);
        var assignment = ManifestStore.SanitizePathSegment(folder.Assignment);
        var dir = Path.Combine(_config.DownloadRoot, className, student, assignment);
        return Path.Combine(dir, file.FileName);
    }
}
