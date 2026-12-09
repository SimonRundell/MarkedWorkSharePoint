# MarkedWorkSharePoint - Progress Notes

## Resuming in a new session

Read `SPEC.md` first - it's the full specification this scaffold was built from, including the
reasoning behind every design choice, the data model, and the acceptance criteria. Read this file
second, then read the actual code in `MarkedWorkSharePoint/` - it's the source of truth, this file only
describes it. The sibling project this was forked from,
`..\SharePointScraper\` (and its own `README.md`/`PROGRESS.md`), is where the sign-in/throttle/REST
plumbing originally came from and where several hard-won bugs were already fixed - don't re-discover
them (see "Lessons carried over" below).

The user runs the app themselves (`dotnet run` from `MarkedWorkSharePoint/`) and reports back - the
assistant cannot launch the GUI directly (sandboxed environment blocks it). Never ask the user to paste
raw cookie values; the app logs cookie *names* only to a local file under `log/`, never to chat.

## Status: scaffold built, core flow verified end-to-end in VS2026

This was a from-scratch scaffold written directly from `SPEC.md`, reusing SharePointScraper's proven
sign-in/throttle/REST code where the spec says to, and implementing the new per-file listing, download
engine, manifest, and grid UI described there. The user has since run it for real inside Visual Studio
2026 against an actual class site: sign-in, the per-file scan, and a download all worked. The
`Submitted Files` tree was confirmed to have the same `Student -> Assignment -> Files` shape as
`Working Files` did in the original project (SPEC.md §14 Q1 - now resolved, no code change needed).

### What's implemented

- **Config** (`Config/AppConfig.cs`): multi-class list, tenant root, throttle delay/jitter/retries, date
  format, plus two new settings the original didn't have: `DownloadRoot` and `SkipUnchangedOnDownload`.
  No folder-structure picker - the root is hardcoded to `Student Work/Submitted Files`.
- **Crawling** (`Services/SharePointClient.cs`): `CrawlAsync` carries over the original's throttled
  `GetWithThrottleAsync`, the empty-result-retry safety net, and the fast per-student `$expand` tree
  pull - but now emits **one record per file** instead of collapsing to each student's latest file, and
  emits a placeholder `(no files found)` record for a student with an empty/missing Submitted Files
  folder.
- **Downloading** (`Services/SharePointClient.cs` `DownloadFileAsync`, `Services/DownloadQueue.cs`):
  streams each file via `_api/web/GetFileByServerRelativeUrl('...')/$value` straight to a
  `{file}.part` on disk, renaming to the final name only on success; same per-request throttle
  delay/jitter and 429/503 backoff as every listing call; one file failing logs and marks that row
  `DownloadFailed` without aborting the rest of the queue.
- **Local tracking** (`Services/ManifestStore.cs`, `Models/ManifestEntry.cs`): a per-class
  `.manifest.json` under `DownloadRoot\{Class}\` records what's been downloaded (with the SharePoint
  size/modified-time at download time, to detect resubmissions) and which files are ticked `Marked`.
  Never written back to SharePoint.
- **UI** (`MainForm.cs`): results grid with a `Selected` checkbox column, a `Marked` checkbox column, a
  free-text filter box, three quick-filter checkboxes (not downloaded / changed since download /
  unmarked), a summary line, Select all visible/none, Download selected (with its own progress/cancel),
  Rescan, Open download folder, and double-click-to-open-local-copy on a downloaded row.
- **Carried over near-verbatim**: `Services/FileLogger.cs`, `Services/EmbeddedAssets.cs`, the WebView2
  sign-in tab + `PollForSignInAsync` pattern, `AboutForm.cs` (text updated), the publish profile and its
  `IncludeNativeLibrariesForSelfExtract`/embedded-resource fixes for a genuinely standalone single-file
  publish.

### Lessons carried over from SharePointScraper - do not re-break these

1. **`[JsonPropertyName("value")]` on the OData wrapper.** SharePoint's REST envelope is lowercase
   `{"value":[...]}`; `System.Text.Json` is case-sensitive by default. Missing this attribute silently
   produces an empty list with no exception - this cost the original project a multi-day debugging
   session (see its `PROGRESS.md` entry 10). Kept intact in this fork's `SharePointClient.ODataList<T>`.
2. **Re-fetch the cookie header fresh before every single request**, never snapshot it once per
   crawl/download batch - a stale-but-syntactically-valid snapshot was observed to cause silent empty
   results in the original.
3. **Throttle every request, listing and download alike, one at a time, with delay+jitter and
   429/503 backoff.** Not a tuning knob - a faster, unthrottled version of this kind of tool got the
   user's account suspended by IT. `DownloadFileAsync` applies the same per-request delay as
   `GetWithThrottleAsync`.
4. **Single-file publish needs `IncludeNativeLibrariesForSelfExtract`** (WebView2's native DLLs aren't
   bundled by `PublishSingleFile` otherwise) **and embedded, not `Content`/`None`, app assets** (icon,
   logo) - `PublishSingleFile` only bundles managed assemblies, not loose files copied via
   `CopyToOutputDirectory`. Both are applied in this fork (`EmbeddedResource` in the `.csproj`,
   `IncludeNativeLibrariesForSelfExtract` in `FolderProfile.pubxml`) and confirmed by
   `dotnet publish -p:PublishProfile=FolderProfile` producing exactly one ~156MB
   `MarkedWorkSharePoint.exe` with no loose files alongside it - still not specifically tested after
   copying that exe to a different machine (only run so far from the publish folder itself).

### Not yet done / explicitly deferred

See `SPEC.md` §13 ("Future / stretch phases") for things deliberately left out of this scaffold:
read-only preview before download, zip packaging, uploading feedback/grades back to SharePoint, CSV
export. None of these are started.

## Open items - resolve before relying on this for real marking

**Resolved**, confirmed by the user running the app in Visual Studio 2026 against a real class site:

- Builds and runs cleanly (`dotnet build` was also verified directly during scaffolding - 0
  warnings/errors - and `dotnet publish -p:PublishProfile=FolderProfile` produces a working single-file
  exe).
- `Submitted Files` does have the same `Student -> Assignment -> Files` shape as `Working Files` did in
  the original project (SPEC.md §14 Q1) - `GetStudentTreeAsync`'s `$expand` query needed no changes.
- The download path (`DownloadFileAsync` streaming-to-disk, `.part`-then-rename) works against real
  files.

**Still open**:

1. **Manifest/resubmission detection never exercised.** `ManifestStore.Apply`'s
   `ChangedSinceDownload` detection (comparing current `Length`/`TimeLastModified` against what was
   recorded at download time) needs a real "download it, then have someone resubmit, then rescan" cycle
   to confirm it actually flags correctly rather than just compiling.
2. **Grid row styling** (`Grid_RowPrePaint`, called manually after filter/selection changes rather than
   wired to the grid's own `RowPrePaint` event) hasn't been explicitly confirmed - worth checking the
   colour-by-status and greyed-out-placeholder-row behaviour looks right, now that the app is known to
   run.
3. **Marked checkbox persistence across restart** and the three quick-filter checkboxes
   (not-downloaded/changed/unmarked) haven't been specifically called out as tested yet, even though the
   core scan/download flow is confirmed working.

## Files

- `MarkedWorkSharePoint/MainForm.cs` - main window: sign-in tab, filterable results grid (selection,
  marking, status colouring), scan orchestration, download orchestration, action bar.
- `MarkedWorkSharePoint/SettingsForm.cs` - modal settings dialog (class list, throttle delay/jitter, date
  format, download destination, skip-unchanged toggle).
- `MarkedWorkSharePoint/AboutForm.cs` - modal About dialog.
- `MarkedWorkSharePoint/Services/SharePointClient.cs` - throttled REST crawler (per-file results) +
  streaming file downloader.
- `MarkedWorkSharePoint/Services/DownloadQueue.cs` - serial, cancellable, resilient download
  orchestration over a selected set of records.
- `MarkedWorkSharePoint/Services/ManifestStore.cs` - per-class local JSON manifest (download
  state/marked flags), never synced to SharePoint.
- `MarkedWorkSharePoint/Services/FileLogger.cs` - one timestamped log file per run under `log/`.
- `MarkedWorkSharePoint/Services/EmbeddedAssets.cs` - loads icon/logo from embedded assembly resources.
- `MarkedWorkSharePoint/Config/AppConfig.cs` - settings model + `.config.json` loader/saver.
- `MarkedWorkSharePoint/Models/SubmittedFileRecord.cs` - one grid row (file or "no files found"
  placeholder), with `INotifyPropertyChanged` so checkbox/status edits refresh the bound grid live.
- `MarkedWorkSharePoint/Models/ManifestEntry.cs` - one persisted manifest record.
- `MarkedWorkSharePoint/Properties/PublishProfiles/FolderProfile.pubxml` - self-contained single-file
  `win-x64` publish profile.
