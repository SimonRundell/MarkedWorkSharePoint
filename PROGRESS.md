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

### 2026-12-09: grid/download granularity changed from per-file to per-folder

After using the per-file grid for real, the row-per-file design (SPEC.md §4.2-§4.4) turned out to be the
wrong shape: a submission is an assignment *folder*, not any single file inside it, so selecting and
downloading needed to act on the whole folder, not one ticked file at a time. Changed, confirmed by a
clean `dotnet build`:

- **`SubmittedFileRecord` replaced by `SubmittedFolderRecord` + `SubmittedFileEntry`**
  (`Models/SubmittedFolderRecord.cs`, `Models/SubmittedFileEntry.cs`, `Models/DownloadState.cs`). One grid
  row is now one assignment folder, holding a `List<SubmittedFileEntry>` for every file inside it.
  `LastModifiedUtc`/`SizeBytes` are aggregates (latest/`Sum`) over that list; `Status` is the worst case
  across the folder's files, in order: `DownloadFailed` > `ChangedSinceDownload` > all-`Downloaded` >
  all-`NotDownloaded` > else `PartiallyDownloaded` (new enum value). `IsPlaceholder` now also fires per
  empty assignment folder, not just when a student has none at all.
- **`SharePointClient.CrawlAsync`** emits one `SubmittedFolderRecord` per assignment folder instead of one
  record per file; `GetStudentTreeAsync`'s tuple now also carries the assignment folder's own
  `ServerRelativeUrl` (needed as the folder's manifest key).
- **`ManifestStore`** now tracks two things at different granularity: per-file entries (`UpsertFile`/
  `FindFile`, keyed by the file's own `ServerRelativeUrl`) for resubmission detection and skip-unchanged,
  and per-folder `Marked` flags (`SetFolderMarked`, keyed by the assignment folder's `ServerRelativeUrl`,
  new `ManifestFolderMark` model) since marking now acts on the whole submission. The on-disk
  `.manifest.json` shape changed (`{Files:[...], Folders:[...]}` instead of a bare list) - an old-format
  manifest fails to parse and is treated as empty (falls back to "not downloaded", same as a corrupt
  file always did), not worth a migration given the manifest was "never exercised for real" per the open
  items below.
- **`DownloadQueue.RunAsync`** takes the selected `SubmittedFolderRecord`s, flattens to one job per
  underlying file (so throttling/skip-unchanged/manifest tracking still happen per file - a folder with
  nine unchanged files and one resubmission only re-fetches the one that changed), and calls
  `folder.NotifyFilesChanged()` after each file so the row's aggregate `Status` column updates live.
- **`MainForm`**: grid columns are now Selected / Student / Assignment / **Files** (count, e.g. "3
  files") / Modified / Size / Status / Marked - the old `File name` column is gone, since a row is no
  longer one file. Double-click now opens the folder's local download destination in Explorer (there's no
  longer a single "the" file to open). Free-text filter still matches filenames inside a folder, just not
  via a visible column.
- `SPEC.md` §4.2-§4.4 still describe the original per-file design - not rewritten (kept as the original
  brief per its own convention) but flagged with a dated note pointing here.

### 2026-12-10: discovered an extra folder level - "Version N" resubmission subfolders

Running the per-folder grid against a real site, every assignment folder showed up empty ("(no files
found)") even for students who'd clearly submitted. The user checked SharePoint directly
(`Student Work > Submitted files > {Student} > {Assignment}`) and found the assignment folder itself
holds no files - instead it contains one subfolder per turn-in, named `Version 1`, `Version 2`, `Version
3`, each holding that turn-in's actual file(s). This is Teams Assignments' resubmission behaviour: a
resubmission creates a new `Version N` folder rather than replacing the file in place. SPEC.md §14 Q1's
"confirmed, no code change needed" was therefore only true for assignments nobody had resubmitted yet -
the shape genuinely varies per assignment.

Fixed in `Services/SharePointClient.cs`:

- `GetStudentTreeAsync`'s query now expands one level deeper (`Folders/Folders,Folders/Folders/Files`),
  so each assignment folder's own subfolders (if any) come back in the same single per-student request -
  no extra round-trips, same throttle discipline.
- New `ResolveCurrentVersionFiles(AssignmentFolderDto)`: files directly in the assignment folder win
  outright (no resubmission yet); otherwise, among `Version N` subfolders, the highest-numbered one is
  used (confirmed with the user: **latest version only**, not full resubmission history) - the others
  are not shown or downloaded. If a subfolder's name doesn't parse as `Version N` (confirmed with the
  user this should be handled rather than assumed away), it falls back to whichever subfolder holds the
  single most recently modified file, and logs that it had to guess.
- `AssignmentFolderDto` now has its own nested `Folders` list (reused recursively for the version-folder
  shape, since it's the same Name/ServerRelativeUrl/Files/Folders structure).

**Known limitation, not fixed (flagging rather than solving - out of scope for this round):** the
manifest's "Changed since download" detection (§4.7) compares a file's `Length`/`TimeLastModified` at the
same `ServerRelativeUrl` against what was recorded at download time. A resubmission through the
Version-N mechanism is a brand new path (`.../Unit 1 Worksheet/Version 2/essay.docx` vs
`.../Version 1/essay.docx`), never seen before - so it correctly shows as `Not downloaded` (prompting a
re-fetch, which is the practically important part) rather than the more informative `Changed since
download`/resubmission label. Revisit if that distinction turns out to matter day-to-day.

**Not yet verified**: whether SharePoint's classic REST actually returns correct data for a two-level-deep
nested `$expand` (`Folders/Folders/Files`) the same way the one-level version was confirmed to - this is
new, untested against a real site. If it doesn't work (e.g. truncated/empty nested data), the fallback
behaviour is simply "looks like still no files", same as before this fix, so it should fail safe rather
than silently wrong - but needs a real rescan to confirm the Version N files actually show up now.

### 2026-12-10: sortable grid columns

The results grid is bound to a `BindingList<SubmittedFolderRecord>`, which doesn't support the
`DataGridView`'s own automatic column sort (clicking a header would throw). Added manual sorting instead:
every sortable column's `SortMode` is `Programmatic`; `MainForm.Grid_ColumnHeaderMouseClick` tracks
`_sortColumn`/`_sortAscending` (click again on the same column to reverse) and sets the header's sort
glyph, then `ApplyFilter` re-runs through a new `OrderRecords` helper before rebinding. Sorting is by the
record's real underlying value, not its display string - Size sorts by `SizeBytes`, Status by severity
order (`DownloadFailed` worst), not the text shown in the cell - with a Student-then-Assignment tie-break
so equal values still land in a stable, readable order. The `Selected` checkbox column is `NotSortable`
(sorting by a transient per-session tick doesn't mean anything).

### 2026-12-10: added a course Title alongside each class Code in Settings

Course codes for different courses can look near-identical (e.g. `U2FTUCO06A` vs `U2FTUCO06B`), so the
Settings class list now stores a full course title per code, not just the code:

- New `Config/ClassEntry.cs` (`Code` + `Title`, `ToString()` => `"{Code} - {Title}"` for the dropdown).
  `AppConfig.ClassNames` (bare `List<string>`) replaced by `AppConfig.Classes` (`List<ClassEntry>`).
  `SelectedClassName` is unchanged - still just the Code, since that's what's actually used to build the
  SharePoint URL (`BaseSiteUrl`/`RootFolderServerRelativeUrl`).
- `AppConfig.Load()` migrates an older `.config.json`'s bare `ClassNames` array into `Classes` (Title
  blank) the first time it's loaded, so upgrading doesn't silently drop an already-configured class list.
- `SettingsForm`: the "Add class" row is now two rows (course code, course title) sharing one Add
  button (`RowSpan`) - the button stays disabled until both are filled in, so a code can't be added
  without a title (the whole point - an untitled entry is exactly as hard to tell apart as before).
  Widened the dialog (640->1040) and the dropdown now sizes itself (`TextRenderer.MeasureText`) to the
  longest "Code - Title" entry rather than a guessed fixed width, so a long title isn't cut off either in
  the closed box or the open dropdown list.
- Republished as the standalone exe (`dotnet publish -p:PublishProfile=FolderProfile`) - the
  `bin\Release\net8.0-windows\publish\win-x64\MarkedWorkSharePoint.exe` on disk includes this change.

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
- `MarkedWorkSharePoint/Services/SharePointClient.cs` - throttled REST crawler (one result per assignment
  folder, each carrying every file inside it) + streaming file downloader.
- `MarkedWorkSharePoint/Services/DownloadQueue.cs` - serial, cancellable, resilient download
  orchestration, flattening a selected set of folder-records down to one job per underlying file.
- `MarkedWorkSharePoint/Services/ManifestStore.cs` - per-class local JSON manifest: per-file download
  state (resubmission detection) plus per-folder marked flags, never synced to SharePoint.
- `MarkedWorkSharePoint/Services/FileLogger.cs` - one timestamped log file per run under `log/`.
- `MarkedWorkSharePoint/Services/EmbeddedAssets.cs` - loads icon/logo from embedded assembly resources.
- `MarkedWorkSharePoint/Config/AppConfig.cs` - settings model + `.config.json` loader/saver (with
  migration from an older code-only class list - see the 2026-12-10 Course Title entry above).
- `MarkedWorkSharePoint/Config/ClassEntry.cs` - one class site's course code + title, for the Settings
  class list/dropdown.
- `MarkedWorkSharePoint/Models/SubmittedFolderRecord.cs` - one grid row: one assignment folder and every
  file inside it, with `INotifyPropertyChanged` so checkbox/status edits refresh the bound grid live.
- `MarkedWorkSharePoint/Models/SubmittedFileEntry.cs` - one actual file inside a `SubmittedFolderRecord`.
- `MarkedWorkSharePoint/Models/DownloadState.cs` - the per-file/aggregate-per-folder download status enum.
- `MarkedWorkSharePoint/Models/ManifestEntry.cs` - one persisted per-file download record, plus
  `ManifestFolderMark` for the per-folder marked flag.
- `MarkedWorkSharePoint/Properties/PublishProfiles/FolderProfile.pubxml` - self-contained single-file
  `win-x64` publish profile.
