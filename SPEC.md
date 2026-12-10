# MarkedWorkSharePoint - Specification

A fork of **SharePointScraper** (`https://github.com/SimonRundell/SharePointScraper`), retargeted from
*watching students work live* to *collecting their finished submissions for marking*.

This document is the brief for a Claude Agent (or any developer) building the new app. It assumes the
agent starts by reading the original project at
`C:\Users\simonrundell\OneDrive - Exeter College\Development\SharePointScraper\` - most of the plumbing
(sign-in, throttling, REST calls, config, logging) should be carried over close to as-is. Sections below
say explicitly what to keep, what to change, and what to drop.

> **Status**: this spec has been implemented and the core flow (sign-in, per-file scan, download) has
> been run and confirmed working against a real class site in Visual Studio 2026 - see `PROGRESS.md`
> for current build status and what's been verified vs. still outstanding. In particular, the open
> question in §14.1 below about whether `Submitted Files` shares `Working Files`' folder structure is
> resolved: it does, confirmed on a real site, no code change was needed. This document is kept as the
> original design brief, not updated to track implementation status - treat `PROGRESS.md` as current.
>
> **2026-12-09 revision**: §4.2-§4.4 below describe a one-row-per-**file** grid, which is what was first
> built. That's since been changed to one row per **assignment folder** (every file inside it downloaded
> together, no `File name` column) - the reasoning actually turned out to match the original
> SharePointScraper's complaint about collapsing to "latest file only": a teacher marks a *submission*,
> not an individual file within it. See `PROGRESS.md` for the current model/grid/manifest shape.

## 1. Purpose

SharePointScraper's "Working Files" mode exists to watch a student's document *while they're still
writing it*, live, in Office Online. That's not what's needed for marking. Once work is due, the teacher
needs to know, per student, per assignment: **what did they actually submit, and how do I get all of it
onto my own machine quickly so I can mark it** (open it in desktop Word/Excel/etc., annotate, grade) -
without clicking through 20+ individual SharePoint folders by hand, and without hammering SharePoint's
API (the throttling discipline from the original app is a hard carry-over requirement, not optional).

MarkedWorkSharePoint is a sibling app, built from the same proven plumbing, that:

1. Signs in the same way (embedded WebView2, cookie-lifting, no Azure AD app registration).
2. Scans only the `Student Work/Submitted Files` tree (never `Working Files`).
3. Lists **every** file found per student/assignment - not just the latest one - since a submission can
   legitimately be more than one file (a `.docx` plus supporting images, a `.pptx` plus a `.zip`, etc.).
4. Lets the teacher select some or all of that listing and download it to a local folder, mirroring the
   SharePoint structure, named sensibly, throttled the same way every other request in this app family is.
5. Tracks, across repeated runs close to a deadline, what's new or changed since the last download, and
   lets the teacher mark off which files/students they've already dealt with.

## 2. Non-goals (deliberately dropped from the original)

- **No live Office Online viewer / editor window.** Marking happens on the downloaded local copy, in
  whatever desktop app the teacher normally uses. (A read-only "preview in browser before downloading"
  button is an acceptable optional extra - see §15 - but it is not the primary interaction.)
- **No periodic background re-scan / "watch while they type" loop.** Submitted work doesn't change
  second-to-second the way in-progress work does. A manual "Rescan" action (plus the optional incremental
  re-check described in §5.7) replaces `RescanPeriodicallyAsync`.
- **No "Working Files" folder option.** `AppConfig.FolderSuffixOptions` collapses to a single, fixed
  `Student Work/Submitted Files` path - don't carry over the folder-structure picker in Settings.
- **No "most recent file per student" collapsing.** Every file under every assignment folder is a row of
  its own.

## 3. User workflow (narrative)

1. Teacher launches the app, picks the class in Settings (same multi-class list as the original),
   clicks **Load {class}**.
2. Embedded browser tab handles normal Microsoft 365 sign-in (SSO/MFA). The app auto-detects sign-in
   (same `FedAuth` cookie + host-match poll as the original) and starts the scan automatically.
3. The app crawls `Student Work/Submitted Files` for that site and lists **every file** under every
   student's every assignment folder: student, assignment, filename, size, last modified.
4. The teacher reviews the listing - this immediately surfaces students with no submission, students with
   unexpected extra files, wrong file types, etc., before any downloading happens.
5. The teacher selects what to fetch - anything from a single file to "everything" - and clicks **Download
   selected**. Files are pulled down one at a time (throttled, same discipline as every other request),
   landing in a local folder tree that mirrors the SharePoint one.
6. The teacher works through the downloaded files in their normal desktop tools. Back in the app, they can
   tick files off as **Marked** to keep track of progress across a marking session (persisted locally, not
   written back to SharePoint).
7. Closer to or after the deadline, the teacher clicks **Rescan** again. New or changed files (resubmissions)
   are flagged distinctly in the grid so they know what to re-download and re-mark.

## 4. Functional requirements

### 4.1 Sign-in & class selection - *carry over almost unchanged*

Reuse `MainForm`'s WebView2 tab, `PollForSignInAsync`, and `GetCookieHeaderAsync` pattern from
SharePointScraper verbatim. Reuse the multi-class list (`AppConfig.ClassNames` /
`SelectedClassName`) and the "Load {class}" dynamic button label. Tenant root URL stays a fixed,
non-UI-editable setting as in the original.

### 4.2 Scanning the Submitted Files tree

- Root path is always `/sites/{SelectedClassName}/Student Work/Submitted Files` - no folder-type picker
  in Settings for this app.
- Reuse `SharePointClient`'s throttled `GetWithThrottleAsync`, the empty-result-retries-once safety net
  (`GetListWithEmptyRetryAsync`), and the fast per-student `$expand=Folders,Folders/Files` tree pull
  (`GetStudentTreeAsync`) - these solved real, hard-won bugs (see the original's `PROGRESS.md` §10) and
  must not be re-broken. Keep the `[JsonPropertyName("value")]` fix on the OData wrapper.
- **Change from the original:** `CrawlAsync` must emit **one record per file**, not one record per
  student. Drop the `GroupBy(r => r.Student).OrderByDescending(...).First()` collapsing step entirely -
  every file in every assignment folder for every student is a row in the result set.
- Filter out `Forms` and folders starting with `_` exactly as the original does (SharePoint system
  folders), and additionally skip zero-byte placeholder/lock files if any show up in practice (confirm
  against a real site before adding this - don't guess at Office's lock-file naming convention, log
  anything filtered out so it's visible rather than silently hidden).

### 4.3 Results view - the listing

A `DataGridView` (or similar grid), one row per **file** (not per student), with columns:

| Column | Notes |
|---|---|
| ☐ (checkbox) | selection for download/marking actions |
| Student | |
| Assignment | the subfolder name under the student's folder |
| File name | |
| Last modified | local time, configurable format, same as original's `DateFormat` setting |
| Size | bytes, human-readable (e.g. "214 KB") |
| Status | `Not downloaded` / `Downloaded` / `Changed since download` / `Download failed` |
| Marked | checkbox, persisted locally (see §4.8) |

Support, at minimum:

- **Group/sort by Student** (so all of one student's files are visually together) - a grouped grid or a
  `Student` then `Assignment` then `File name` sort order by default satisfies this; a tree-style grid
  (student -> assignment -> file) is a nicer stretch goal but not required for v1.
- **Filter/search box** - free text filtering across Student/Assignment/File name, and quick-filter
  toggles for "only not-yet-downloaded", "only changed since last download", "only unmarked".
- A **summary line** above the grid: total students found, students with zero files (flag these - a
  student with no submitted-files folder at all, or an empty one, is exactly the kind of thing a teacher
  needs to see before a deadline), total files, total size.

### 4.4 Selection

- Checkbox per row, plus header checkbox for select-all/select-none (respecting current filter - "select
  all visible", not literally every row ever found).
- Right-click / toolbar actions: "Select all for this student", "Select all not yet downloaded", "Select
  all changed since last download".

### 4.5 Download engine

- **Endpoint**: SharePoint classic REST's binary download, `GET {baseSiteUrl}/_api/web/GetFileByServerRelativeUrl('{serverRelativeUrl}')/$value`,
  using the same cookie-header-per-request pattern as every other call in `SharePointClient`
  (`_getCookieHeader` re-fetched fresh before each request - do not snapshot once for a whole batch,
  per the original's hard-learned lesson in `PROGRESS.md` §6/§10 about stale cookie snapshots).
- **Must stream to disk, not buffer the whole file in memory** - `GetWithThrottleAsync` in the original
  reads the whole response body into a `string` (fine for JSON metadata, wrong for a 40MB video or a
  `.zip` of assets). Add a new method, e.g. `DownloadFileAsync(serverRelativeUrl, destinationPath, ct)`,
  that uses `HttpCompletionOption.ResponseHeadersRead` and copies the response stream directly to a
  `FileStream`.
- **Same throttle discipline as every other request**: the configured base-delay + jitter between every
  single file download, one file at a time, never in parallel. Same 429/503 backoff/retry logic as
  `GetWithThrottleAsync`. This is not a tuning knob - see the original README's explanation of why (a
  prior fast version of this kind of tool got the user's account suspended by IT).
- **Write-then-rename**: download to `{destination}.part` and rename to the final name only on success,
  so a cancelled/failed download never leaves a file that looks complete but isn't.
- **Progress reporting**: overall progress (files done / total selected) plus current file name, in the
  same progress-bar-plus-label style as the original's scan progress. Per-row status updates live in the
  grid as each file completes (`Status` column flips to `Downloaded` or `Download failed`).
- **Cancellable**: a Cancel button stops the queue after the file currently in flight finishes (don't
  abort mid-stream and leave a half-written file lying around under its final name - the `.part` +
  rename approach above already protects against this).
- **Resilience**: one file failing (network error, 403 on a locked file, whatever) must not abort the
  rest of the queue - log it, mark that row `Download failed`, move on. Summarise failures at the end
  ("38/40 downloaded, 2 failed - see log").

### 4.6 Local file organisation & naming

- **Destination root** is a configurable local folder (new setting, e.g. `DownloadRoot`, default
  `Documents\MarkedWorkSharePoint`).
- **Mirror the SharePoint structure** under a per-class, per-scan-context folder:
  `{DownloadRoot}\{ClassName}\{Student}\{Assignment}\{original filename}`.
- Sanitise `Student` and `Assignment` for filesystem-illegal characters (SharePoint folder names can
  contain characters Windows paths can't - strip/replace `\ / : * ? " < > |`), but otherwise preserve the
  original filename exactly as stored - markers/rubrics may reference exact filenames.
- If a file with the same target path already exists from a previous download and its SharePoint
  `Length`/`TimeLastModified` are unchanged, **skip re-downloading it** by default (see §4.7) - but allow
  a "force re-download" override in case a local copy was edited/corrupted.

### 4.7 Change detection / resubmission handling

- Keep a small local manifest (JSON, one entry per file, keyed by `ServerRelativeUrl`) recording what was
  downloaded and when: local path, the SharePoint `Length` and `TimeLastModified` at download time, and
  the marked/unmarked flag (§4.8). Store it at `{DownloadRoot}\{ClassName}\.manifest.json` or similar -
  pick one durable location and document it in code, this is new, no equivalent exists in the original.
- On every scan (including a manual **Rescan**), compare each found file's current `Length`/
  `TimeLastModified` against the manifest entry for that `ServerRelativeUrl`:
  - Not in manifest -> `Status = Not downloaded`.
  - In manifest, same Length+TimeLastModified -> `Status = Downloaded`.
  - In manifest, but either differs -> `Status = Changed since download` (a resubmission) - this is the
    signal a teacher watching for late resubmissions actually needs.
- Downloading a file updates its manifest entry (and clears any `Changed since download` status).

### 4.8 Marking-progress tracking

- A `Marked` checkbox per row, independent of download status (a teacher might mark a file they opened
  without ever using this app's download feature, or might want to tick things off as they work through a
  pile of already-downloaded files).
- Persisted in the same local manifest as §4.7, keyed by `ServerRelativeUrl`, so it survives app restarts
  and rescans. **Never written back to SharePoint** - this is a personal local tracking aid only, not a
  grade or feedback mechanism.
- A quick filter (see §4.3) to show only unmarked rows is the main point of this feature - it's how a
  teacher resumes a half-finished marking session.

### 4.9 Settings

Carry over from the original: class list (add/remove), base delay/jitter, max retries, date format.
Changes for this app:

- **Remove** the folder-structure picker (`FolderSuffixOptions` / `SelectedFolderSuffix`) - always
  `Student Work/Submitted Files`.
- **Add** `DownloadRoot` (local folder picker, with a sensible default and a "Browse..." button using a
  standard folder browser dialog).
- **Add** a toggle for "skip files already downloaded and unchanged" vs "always re-download selected
  files" (default: skip - see §4.6).

### 4.10 Logging

Reuse `FileLogger` as-is: one timestamped file per run under `log/`, cookie *names* only (never values),
every request made, every response status. Add log lines for: every download started/completed/failed
(with byte counts), every manifest write, every file filtered out of a scan (see §4.2's note on skipped
system/lock files).

### 4.11 About / licensing

Carry over `AboutForm` as-is in spirit: same Exeter College branding, same author/department credit line,
same CC BY-NC-SA 4.0 licence precis + link (this is a standing licensing preference for this author's
tools, not specific to the original app - keep it). Update the embedded app icon/title text to the new
app's name; the Exeter College logo asset can be reused unchanged.

## 5. Non-functional requirements

- **Throttling is non-negotiable.** Every single HTTP call this app makes to SharePoint - listing calls
  *and* file downloads - goes through the same serial, delayed, jittered, backoff-on-429/503 path. Do not
  add a "fast mode", do not parallelise downloads even as an option. This was the cause of a real account
  suspension on the original project; treat it as a hard constraint, not a default to be relaxed later.
- **No Microsoft Graph, no Azure AD app registration** - same constraint as the original, same reason (none
  is available to this user). Auth is entirely the lifted-cookie-from-interactive-WebView2-session
  mechanism against the classic `_api/web/...` REST surface.
- **Large files must not be buffered fully in memory** (see §4.5) - a class set of video submissions or
  design-tool export bundles could otherwise spike memory badly.
- **Never log cookie values**, only cookie names - identical rule to the original, don't regress it.
- **.NET 8, WinForms, Windows-only, self-contained single-file publish** - same target as the original
  (`net8.0-windows`, `win-x64`), so it can be built and distributed the same way, including the
  `IncludeNativeLibrariesForSelfExtract` / embedded-resource lessons the original already learned the
  hard way for WebView2's native DLLs and the app's own icon/logo assets (see the original's
  `PROGRESS.md` Phase 4) - don't rediscover that bug, just carry the fix forward.

## 6. Data model

```csharp
// One row = one file found under Student Work/Submitted Files.
public class SubmittedFileRecord
{
    public string Student { get; set; } = "";
    public string Assignment { get; set; } = "";
    public string FileName { get; set; } = "";
    public string ServerRelativeUrl { get; set; } = "";
    public DateTime? LastModifiedUtc { get; set; }
    public long SizeBytes { get; set; }

    // Populated by cross-referencing the local manifest after each scan - not from SharePoint.
    public DownloadState Status { get; set; } = DownloadState.NotDownloaded;
    public bool Marked { get; set; }
    public string? LocalPath { get; set; }
}

public enum DownloadState { NotDownloaded, Downloaded, ChangedSinceDownload, DownloadFailed }
```

```csharp
// One manifest entry per file ever downloaded, keyed by ServerRelativeUrl. Persisted as JSON
// at {DownloadRoot}\{ClassName}\.manifest.json.
public class ManifestEntry
{
    public string ServerRelativeUrl { get; set; } = "";
    public string LocalPath { get; set; } = "";
    public DateTime DownloadedAtUtc { get; set; }
    public DateTime SharePointLastModifiedUtc { get; set; } // value at time of download
    public long SharePointSizeBytes { get; set; }            // value at time of download
    public bool Marked { get; set; }
}
```

## 7. Configuration schema (`.config.json`)

```jsonc
{
  "TenantRootUrl": "https://adexecollacuk.sharepoint.com",
  "ClassNames": ["U2FTUCO06A", "U2FTUCO06B"],
  "SelectedClassName": "U2FTUCO06A",
  "BaseDelayMs": 200,
  "JitterMs": 300,
  "MaxRetries": 5,
  "DateFormat": "dd/MM/yyyy HH:mm",
  "DownloadRoot": "C:\\Users\\<user>\\Documents\\MarkedWorkSharePoint",
  "SkipUnchangedOnDownload": true
}
```

(`RootFolderServerRelativeUrl` becomes a fixed computed property, `/sites/{SelectedClassName}/Student Work/Submitted Files` - not stored, not settings-editable.)

## 8. Architecture - what to reuse from SharePointScraper vs. what's new

**Reuse near-verbatim** (copy, then adapt the few call-sites that need the behaviour changes above):

- `Services/SharePointClient.cs` - keep `GetWithThrottleAsync`, `GetListWithEmptyRetryAsync`,
  `GetStudentTreeAsync`, the `ODataList<T>` / DTO classes, the throttle+backoff logic. Add the new
  `DownloadFileAsync` streaming method (§4.5). Change `CrawlAsync` to stop collapsing to one record per
  student (§4.2).
- `Services/FileLogger.cs` - unchanged.
- `Services/EmbeddedAssets.cs` - unchanged (swap the embedded icon/logo filenames for the new app's own,
  content unchanged).
- `Config/AppConfig.cs` - adapt per §4.9/§7 (remove folder-suffix picker, add `DownloadRoot` +
  `SkipUnchangedOnDownload`).
- The WebView2 sign-in tab, `PollForSignInAsync`, `GetCookieHeaderAsync` pattern from `MainForm.cs`.
- `AboutForm.cs` - unchanged in structure, update text/title only.

**New**:

- `Services/ManifestStore.cs` - load/save the per-class manifest JSON (§6), and the comparison logic that
  turns "found files" + "manifest" into each row's `Status`.
- `Services/DownloadQueue.cs` (or fold into `SharePointClient`) - orchestrates the throttled, serial,
  cancellable download of a selected set of `SubmittedFileRecord`s, writing to disk per §4.5/§4.6,
  updating the manifest and raising progress/per-row-status events back to the UI.
- `Models/SubmittedFileRecord.cs`, `Models/ManifestEntry.cs` (§6).
- Grid/UI changes in `MainForm.cs` for the checkbox column, status column, marked column, filter box,
  download/cancel buttons, and the summary line (§4.3/§4.4).

**Dropped entirely**: `DocumentViewerForm.cs`'s live-editing role (optionally kept as a read-only preview,
§15, but not wired to row-selection the way the original does it), `RescanPeriodicallyAsync` and all
`MonitorIntervalMinutes` config, the folder-structure `ComboBox` in `SettingsForm`.

## 9. Suggested project structure

```
MarkedWorkSharePoint/
  MarkedWorkSharePoint.sln
  MarkedWorkSharePoint/
    MarkedWorkSharePoint.csproj
    Program.cs
    MainForm.cs
    SettingsForm.cs
    AboutForm.cs
    Config/
      AppConfig.cs
    Models/
      SubmittedFileRecord.cs
      ManifestEntry.cs
    Services/
      SharePointClient.cs
      ManifestStore.cs
      DownloadQueue.cs
      FileLogger.cs
      EmbeddedAssets.cs
    Properties/
      PublishProfiles/
        FolderProfile.pubxml
    MarkedWorkSharePoint.ico
    exeter-college-black-text.png
  README.md
  PROGRESS.md
  LICENSE
```

## 10. UI layout (text wireframe)

```
+--------------------------------------------------------------------------------+
| [Load U2FTUCO06A] [Settings] [About]   Status: Signed in.   [progress] 40/40   |
+--------------------------------------------------------------------------------+
| [ Sign in ] [ Results ]  <- tabs, same as original                            |
+--------------------------------------------------------------------------------+
| Summary: 19 students, 2 with no submission, 54 files, 312 MB total            |
| Filter: [___________]  [x] Not downloaded  [ ] Changed  [ ] Unmarked          |
+--------------------------------------------------------------------------------+
| [ ] | Student    | Assignment      | File              | Modified   | Size | Status             | Marked |
| [x] | Abbott, J  | Unit 3 - Essay  | essay.docx         | 02/12 09:14| 48KB | Not downloaded      | [ ]    |
| [x] | Abbott, J  | Unit 3 - Essay  | diagram.png        | 02/12 09:10| 1.1MB| Downloaded          | [x]    |
| [ ] | Baker, S   | Unit 3 - Essay  | (no files found)   |            |      |                     |        |
| ... |
+--------------------------------------------------------------------------------+
| [Select all visible] [Download selected] [Cancel] [Rescan]   log: see file    |
+--------------------------------------------------------------------------------+
```

## 11. Edge cases to handle explicitly

- Student folder exists but has no assignment subfolders, or an assignment folder exists but is empty -
  show the student with a placeholder row/explanatory text ("no files found"), don't just silently omit
  them (a missing submission is exactly the thing a teacher needs this tool to surface).
- Same filename submitted under two different assignment folders for the same student - fine, the full
  local path (`Student\Assignment\file`) disambiguates them; don't flatten paths in a way that would
  collide.
- A file is deleted from SharePoint after being downloaded once - manifest still has the old entry; on
  rescan it simply won't appear in the current results. Decide (and log) whether to leave the stale
  manifest/local-copy entry alone (recommended - don't delete a teacher's local downloaded copy just
  because the source vanished) or flag it informationally. Don't silently delete local files.
- Download fails partway (network blip, 403, file locked for editing by the student at that moment) -
  retry per the existing backoff rules, then mark `Download failed` and continue the queue (§4.5) - never
  abort the whole batch over one file.
- Very large files (video, zipped asset packs) - must not block the UI thread or blow memory; streaming
  download (§4.5) and `async`/`await` throughout, consistent with the original's existing pattern.

## 12. Acceptance criteria

- [ ] Sign-in flow works identically to the original (manual verification against a real class site -
      the agent cannot run/launch the GUI itself; the user will run and report back, same working pattern
      as the original project's `PROGRESS.md` notes).
- [ ] A scan of `Student Work/Submitted Files` lists every file for every student, not just the latest.
- [ ] A student with zero submitted files is visibly shown as such, not omitted.
- [ ] Selecting files and clicking "Download selected" produces a local folder tree
      `{DownloadRoot}\{Class}\{Student}\{Assignment}\{file}` with correct, uncorrupted file contents.
- [ ] Re-running a scan after a download shows `Downloaded` status for unchanged files and does not
      re-download them unless forced.
- [ ] Replacing a file on SharePoint (simulating a resubmission) and rescanning flags it as
      `Changed since download`.
- [ ] The `Marked` checkbox persists across an app restart.
- [ ] Every SharePoint request (listing and download) is visible in the per-run log file with the same
      throttle delay pattern as the original app - confirm no burst of unthrottled requests was
      introduced by the new download path.
- [ ] Cancelling mid-download leaves no corrupted/partial file under its final name.
- [ ] `dotnet publish -p:PublishProfile=FolderProfile` produces a single self-contained
      `MarkedWorkSharePoint.exe` that runs correctly when copied alone to another folder (same test the
      original's Phase 4 called out as not-yet-verified end-to-end - verify it for real this time).

## 13. Future / stretch phases (explicitly out of scope for v1)

- Read-only in-browser preview of a file before downloading (reusing `DocumentViewerForm` in a
  non-editing capacity), as a convenience alongside - not instead of - downloading.
- Packaging a student's (or the whole class's) downloaded files into a `.zip` for easy transfer off the
  marking machine.
- Writing feedback/grades back up to a SharePoint "Feedback" folder after marking - this is a genuinely
  separate workflow (upload, not download) and should be scoped as its own follow-up spec if ever wanted,
  not folded into this one.
- CSV/spreadsheet export of the listing (student, assignment, filename, submitted-on-time check against a
  deadline) for register-style record-keeping.

## 14. Open questions for Simon (resolve before or during build, not blocking a first draft)

1. Does every class site actually use a single `Student Work/Submitted Files` root per student with one
   level of assignment subfolders underneath, the same as `Working Files`? The original's confirmed
   structure (`PROGRESS.md` "Site structure (confirmed)") was only verified for `Working Files` - worth a
   one-off "Diagnose root"-style dump (the original already has this debug button; reuse it against
   `Submitted Files` on a real site) before assuming the structure matches.
2. Multiple classes may be marked close together - should `DownloadRoot` partition by class only, or also
   by an explicit "assignment round"/date stamp, for teachers who reuse the same assignment folder name
   across terms/years?
3. Is a flat grid (sorted by Student/Assignment/File) good enough for day-to-day use, or is the
   tree-style grouped view (§4.3) worth the extra WinForms effort for v1 rather than a later refinement?
