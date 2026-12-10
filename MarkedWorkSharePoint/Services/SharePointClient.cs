using System.Net;
using System.Text.Json;
using MarkedWorkSharePoint.Config;
using MarkedWorkSharePoint.Models;

namespace MarkedWorkSharePoint.Services;

/// <summary>
/// Walks a SharePoint document library via the classic REST API (_api/web/...), authenticated
/// with cookies lifted from an interactively signed-in WebView2 session, and downloads individual
/// files via the same mechanism. Every request - listing AND download - is serialized and throttled;
/// this is carried over unchanged in spirit from SharePointScraper (the app this was forked from),
/// whose README explains why: an earlier, faster tool got the user's account temporarily suspended by
/// IT for hitting SharePoint too aggressively. Do not relax this.
/// </summary>
public class SharePointClient
{
    private readonly HttpClient _http;
    private readonly AppConfig _config;
    private readonly Random _jitter = new();
    private readonly Action<string> _log;
    private readonly Func<Task<string>> _getCookieHeader;

    public int RequestCount { get; private set; }

    /// <param name="getCookieHeader">
    /// Called fresh before every request to pull the current "name=value; ..." cookie header
    /// straight from WebView2's live cookie jar. A snapshot taken once and reused for a whole
    /// multi-minute crawl was observed (in the original project) to sometimes be an incomplete/stale
    /// set even though it looks syntactically valid - re-fetching per request avoids that.
    /// </param>
    public SharePointClient(Func<Task<string>> getCookieHeader, string userAgent, AppConfig config, Action<string> log)
    {
        _config = config;
        _log = log;
        _getCookieHeader = getCookieHeader;

        _http = new HttpClient();
        // Deliberately NOT setting a default Accept header here - GetWithThrottleAsync (metadata/JSON
        // calls) and DownloadFileAsync ($value, raw bytes) need different Accept headers, and a
        // DefaultRequestHeaders entry can't cleanly be overridden per-request. Each method sets its own.
        _http.DefaultRequestHeaders.Add("User-Agent", userAgent);
        _http.Timeout = TimeSpan.FromMinutes(5); // generous - large submissions (video, asset bundles) stream slowly under heavy throttling
    }

    /// <summary>
    /// Recursively walks Submitted Files -> Student -> Assignment -> Files, producing ONE RECORD PER
    /// ASSIGNMENT FOLDER, each carrying every file found inside it (a submission can be more than one
    /// file - marking needs every one of them, not just the newest). A student with no assignment
    /// folders at all, or an assignment folder that's empty, gets an IsPlaceholder record instead, so a
    /// missing submission is visible rather than silently absent from the grid. <paramref name="onProgress"/>,
    /// if given, is called once with (0, totalStudents) as soon as the real student count is known, then
    /// once more per student as their tree comes in.
    /// </summary>
    public async Task<List<SubmittedFolderRecord>> CrawlAsync(string baseSiteUrl, string rootFolderServerRelativeUrl, CancellationToken ct, Action<int, int>? onProgress = null)
    {
        var results = new List<SubmittedFolderRecord>();

        var studentFolders = await GetFoldersAsync(baseSiteUrl, rootFolderServerRelativeUrl, ct);

        if (studentFolders.Count == 0)
        {
            _log("Still no student folders after a retry. Something other than the usual empty-result " +
                 "flakiness is wrong.");
            return results;
        }

        onProgress?.Invoke(0, studentFolders.Count);

        for (var i = 0; i < studentFolders.Count; i++)
        {
            var student = studentFolders[i];
            ct.ThrowIfCancellationRequested();
            var assignments = await GetStudentTreeAsync(baseSiteUrl, student.ServerRelativeUrl, ct);

            if (assignments.Count == 0)
            {
                results.Add(new SubmittedFolderRecord
                {
                    Student = student.Name,
                    Assignment = "",
                    IsPlaceholder = true
                });
            }
            else
            {
                foreach (var (assignmentName, assignmentServerRelativeUrl, files) in assignments)
                {
                    var record = new SubmittedFolderRecord
                    {
                        Student = student.Name,
                        Assignment = assignmentName,
                        ServerRelativeUrl = assignmentServerRelativeUrl,
                        IsPlaceholder = files.Count == 0
                    };

                    foreach (var file in files)
                    {
                        record.Files.Add(new SubmittedFileEntry
                        {
                            FileName = file.Name,
                            ServerRelativeUrl = file.ServerRelativeUrl,
                            LastModifiedUtc = file.TimeLastModified,
                            SizeBytes = long.TryParse(file.Length, out var len) ? len : 0
                        });
                    }

                    results.Add(record);
                }
            }

            onProgress?.Invoke(i + 1, studentFolders.Count);
        }

        return results;
    }

    /// <summary>
    /// Downloads one file's binary content via SharePoint's classic REST $value endpoint, streaming
    /// straight to disk rather than buffering the whole thing in memory the way GetWithThrottleAsync's
    /// string-body pattern does - fine for JSON metadata, wrong for a submission that could be tens of
    /// MB. Writes to "{destinationPath}.part" and renames to destinationPath only on success, so a
    /// cancelled or failed download never leaves a file that looks complete but isn't. Goes through the
    /// exact same per-request throttle delay/jitter and 429/503 backoff as every listing call.
    /// </summary>
    public async Task DownloadFileAsync(string baseSiteUrl, string serverRelativeUrl, string destinationPath, CancellationToken ct)
    {
        var url = $"{baseSiteUrl}/_api/web/GetFileByServerRelativeUrl('{Uri.EscapeDataString(serverRelativeUrl)}')/$value";
        var tempPath = destinationPath + ".part";
        Directory.CreateDirectory(Path.GetDirectoryName(destinationPath)!);

        for (var attempt = 0; attempt <= _config.MaxRetries; attempt++)
        {
            var delay = _config.BaseDelayMs + _jitter.Next(_config.JitterMs);
            await Task.Delay(delay, ct);

            RequestCount++;
            var cookieHeader = await _getCookieHeader();
            var cookieNames = string.Join(",", cookieHeader.Split("; ", StringSplitOptions.RemoveEmptyEntries)
                .Select(c => c.Split('=')[0]));
            _log($"[{RequestCount}] GET (download) {url}  (cookies: {cookieNames})");

            using var request = new HttpRequestMessage(HttpMethod.Get, url);
            request.Headers.Add("Cookie", cookieHeader);
            request.Headers.Add("Accept", "*/*"); // $value returns raw bytes, not JSON

            using var response = await _http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, ct);
            _log($"  <- {(int)response.StatusCode} {response.ReasonPhrase}");

            if (response.StatusCode == HttpStatusCode.TooManyRequests || response.StatusCode == HttpStatusCode.ServiceUnavailable)
            {
                var retryAfter = response.Headers.RetryAfter?.Delta ?? TimeSpan.FromSeconds(Math.Pow(2, attempt + 1));
                _log($"  -> throttled ({(int)response.StatusCode}), backing off {retryAfter.TotalSeconds:F0}s");
                await Task.Delay(retryAfter, ct);
                continue;
            }

            if (!response.IsSuccessStatusCode)
            {
                var body = await response.Content.ReadAsStringAsync(ct);
                throw new InvalidOperationException($"{(int)response.StatusCode} {response.ReasonPhrase} downloading {url}: {body}");
            }

            try
            {
                await using var source = await response.Content.ReadAsStreamAsync(ct);
                await using var dest = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None);
                await source.CopyToAsync(dest, ct);
            }
            catch
            {
                TryDeleteFile(tempPath);
                throw;
            }

            if (File.Exists(destinationPath)) File.Delete(destinationPath);
            File.Move(tempPath, destinationPath);
            _log($"  -> saved '{destinationPath}' ({new FileInfo(destinationPath).Length} bytes)");
            return;
        }

        TryDeleteFile(tempPath);
        throw new InvalidOperationException($"Exceeded max retries downloading {url}");
    }

    private static void TryDeleteFile(string path)
    {
        try { if (File.Exists(path)) File.Delete(path); } catch { /* best-effort cleanup only */ }
    }

    private async Task<List<FolderDto>> GetFoldersAsync(string baseSiteUrl, string serverRelativeUrl, CancellationToken ct)
    {
        var url = $"{baseSiteUrl}/_api/web/GetFolderByServerRelativeUrl('{Uri.EscapeDataString(serverRelativeUrl)}')/Folders?$select=Name,ServerRelativeUrl,ItemCount";
        var items = await GetListWithEmptyRetryAsync<FolderDto>(url, serverRelativeUrl, ct);
        return items.Where(f => f.Name != "Forms" && !f.Name.StartsWith('_')).ToList();
    }

    /// <summary>
    /// Pulls a student's whole assignment-folder/file tree in one request via nested $expand,
    /// instead of one /Folders call plus one /Files call per assignment folder (~1+N requests per
    /// student down to 1). Same empty-result-retries-once safety net as the plain folder listing,
    /// since the underlying flakiness (front-end node hasn't resolved claims yet) is the same.
    /// Expands one level deeper than the assignment folder too: Teams Assignments resubmission
    /// creates a "Version N" subfolder per turn-in rather than replacing the file in place, so an
    /// assignment folder can hold its files directly (no resubmission yet) or only inside Version N
    /// subfolders (one or more resubmissions) - see ResolveCurrentVersionFiles for which one wins.
    /// </summary>
    private async Task<List<(string AssignmentName, string ServerRelativeUrl, List<FileDto> Files)>> GetStudentTreeAsync(string baseSiteUrl, string serverRelativeUrl, CancellationToken ct)
    {
        var url = $"{baseSiteUrl}/_api/web/GetFolderByServerRelativeUrl('{Uri.EscapeDataString(serverRelativeUrl)}')" +
                  "?$expand=Folders,Folders/Files,Folders/Folders,Folders/Folders/Files" +
                  "&$select=Folders/Name,Folders/ServerRelativeUrl,Folders/Files/Name,Folders/Files/ServerRelativeUrl,Folders/Files/TimeLastModified,Folders/Files/Length," +
                  "Folders/Folders/Name,Folders/Folders/ServerRelativeUrl,Folders/Folders/Files/Name,Folders/Folders/Files/ServerRelativeUrl,Folders/Folders/Files/TimeLastModified,Folders/Folders/Files/Length";

        var json = await GetWithThrottleAsync(url, ct);
        var doc = JsonSerializer.Deserialize<StudentTreeDto>(json) ?? new StudentTreeDto();
        var assignments = doc.Folders.Where(f => f.Name != "Forms" && !f.Name.StartsWith('_')).ToList();

        if (assignments.Count == 0)
        {
            _log($"  -> empty assignment list for '{serverRelativeUrl}', retrying once after a short pause...");
            await Task.Delay(TimeSpan.FromSeconds(4), ct);
            json = await GetWithThrottleAsync(url, ct);
            doc = JsonSerializer.Deserialize<StudentTreeDto>(json) ?? new StudentTreeDto();
            assignments = doc.Folders.Where(f => f.Name != "Forms" && !f.Name.StartsWith('_')).ToList();
        }

        return assignments.Select(a => (a.Name, a.ServerRelativeUrl, ResolveCurrentVersionFiles(a))).ToList();
    }

    /// <summary>
    /// Decides which files an assignment folder's row should show/download. Files sitting directly in
    /// the assignment folder (no resubmission yet) win outright. Otherwise, among its "Version N"
    /// subfolders (Teams Assignments creates a new one per turn-in instead of replacing the file in
    /// place), the highest version number is the student's current submission - older versions are
    /// resubmission history, not shown. If no subfolder name parses as "Version N" (an unexpected shape -
    /// log it rather than guess silently), fall back to whichever subfolder holds the single most
    /// recently modified file, as the closest available proxy for "the current one".
    /// </summary>
    private List<FileDto> ResolveCurrentVersionFiles(AssignmentFolderDto assignment)
    {
        if (assignment.Files.Count > 0) return assignment.Files;
        if (assignment.Folders.Count == 0) return new List<FileDto>();

        var versioned = assignment.Folders
            .Select(f => (Folder: f, Version: ParseVersionNumber(f.Name)))
            .Where(x => x.Version.HasValue)
            .ToList();

        if (versioned.Count > 0)
            return versioned.OrderByDescending(x => x.Version!.Value).First().Folder.Files;

        _log($"  -> '{assignment.ServerRelativeUrl}' has subfolders but none match the 'Version N' naming " +
             "pattern - falling back to the subfolder with the most recently modified file.");
        return assignment.Folders
            .OrderByDescending(f => f.Files.Count > 0 ? f.Files.Max(file => file.TimeLastModified) : DateTime.MinValue)
            .First().Files;
    }

    private static int? ParseVersionNumber(string folderName)
    {
        var match = System.Text.RegularExpressions.Regex.Match(folderName, @"version\s*(\d+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        return match.Success ? int.Parse(match.Groups[1].Value) : null;
    }

    /// <summary>
    /// SharePoint's front-end farm has no guaranteed session affinity - a request can land on a node
    /// that hasn't yet resolved permissions/claims for this account against this library, and responds
    /// with a well-formed but empty result instead of an error. A genuinely empty folder is also valid,
    /// so this retries an empty result exactly once (not a loop) rather than assuming either case.
    /// </summary>
    private async Task<List<T>> GetListWithEmptyRetryAsync<T>(string url, string context, CancellationToken ct)
    {
        var json = await GetWithThrottleAsync(url, ct);
        var doc = JsonSerializer.Deserialize<ODataList<T>>(json) ?? new ODataList<T>();
        if (doc.Value.Count > 0) return doc.Value;

        _log($"  -> empty result for '{context}', retrying once after a short pause...");
        await Task.Delay(TimeSpan.FromSeconds(4), ct);
        json = await GetWithThrottleAsync(url, ct);
        doc = JsonSerializer.Deserialize<ODataList<T>>(json) ?? new ODataList<T>();
        return doc.Value;
    }

    private async Task<string> GetWithThrottleAsync(string url, CancellationToken ct)
    {
        var delay = _config.BaseDelayMs + _jitter.Next(_config.JitterMs);
        await Task.Delay(delay, ct);

        for (var attempt = 0; attempt <= _config.MaxRetries; attempt++)
        {
            RequestCount++;
            var cookieHeader = await _getCookieHeader();
            var cookieNames = string.Join(",", cookieHeader.Split("; ", StringSplitOptions.RemoveEmptyEntries)
                .Select(c => c.Split('=')[0]));
            _log($"[{RequestCount}] GET {url}  (cookies: {cookieNames})");

            using var request = new HttpRequestMessage(HttpMethod.Get, url);
            request.Headers.Add("Cookie", cookieHeader);
            request.Headers.Add("Accept", "application/json;odata=nometadata");
            using var response = await _http.SendAsync(request, ct);

            var diag = string.Join(" ", new[] { "SPRequestGuid", "X-SharePointHealthScore", "Cache-Control", "Age", "X-MSEdge-Ref" }
                .Select(h => response.Headers.TryGetValues(h, out var v) ? $"{h}={string.Join(",", v)}" : null)
                .Where(s => s != null));
            _log($"  <- {(int)response.StatusCode} {response.ReasonPhrase} {diag}");

            if (response.StatusCode == HttpStatusCode.TooManyRequests || response.StatusCode == HttpStatusCode.ServiceUnavailable)
            {
                var retryAfter = response.Headers.RetryAfter?.Delta ?? TimeSpan.FromSeconds(Math.Pow(2, attempt + 1));
                _log($"  -> throttled ({(int)response.StatusCode}), backing off {retryAfter.TotalSeconds:F0}s");
                await Task.Delay(retryAfter, ct);
                continue;
            }

            if (!response.IsSuccessStatusCode)
            {
                var body = await response.Content.ReadAsStringAsync(ct);
                throw new InvalidOperationException($"{(int)response.StatusCode} {response.ReasonPhrase} calling {url}: {body}");
            }

            var responseBody = await response.Content.ReadAsStringAsync(ct);
            _log($"  body: {responseBody}");
            return responseBody;
        }

        throw new InvalidOperationException($"Exceeded max retries calling {url}");
    }

    private class ODataList<T>
    {
        // SharePoint's REST envelope wraps the collection as lowercase "value" - every Diagnose dump in
        // the original project showed this (e.g. {"value":[...]}). System.Text.Json's Deserialize is
        // case-sensitive by default, so without this attribute "value" never binds to this PascalCase
        // property - see the original SharePointScraper's PROGRESS.md for the multi-day debugging
        // session this caused the first time around. Keep this attribute.
        [System.Text.Json.Serialization.JsonPropertyName("value")]
        public List<T> Value { get; set; } = new();
    }

    private class FolderDto
    {
        public string Name { get; set; } = "";
        public string ServerRelativeUrl { get; set; } = "";
    }

    private class StudentTreeDto
    {
        public List<AssignmentFolderDto> Folders { get; set; } = new();
    }

    private class AssignmentFolderDto
    {
        public string Name { get; set; } = "";
        public string ServerRelativeUrl { get; set; } = "";
        public List<FileDto> Files { get; set; } = new();

        /// <summary>Resubmission "Version N" subfolders, if any - see ResolveCurrentVersionFiles.</summary>
        public List<AssignmentFolderDto> Folders { get; set; } = new();
    }

    private class FileDto
    {
        public string Name { get; set; } = "";
        public string ServerRelativeUrl { get; set; } = "";
        public DateTime TimeLastModified { get; set; }
        public string Length { get; set; } = "0";
    }
}
