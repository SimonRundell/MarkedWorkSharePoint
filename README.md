# MarkedWorkSharePoint

A .NET 8 WinForms tool for listing and downloading students' submitted coursework from a college
SharePoint site, so a teacher can mark it offline. Forked from
[SharePointScraper](../SharePointScraper) - see `SPEC.md` for the full specification this build was
scaffolded from, and `PROGRESS.md` for build/implementation notes.

## What it does

1. Sign in to the class's SharePoint site once (normal Microsoft 365 SSO/MFA) via an embedded browser tab.
2. Once signed in, the app scans every student's `Student Work/Submitted Files` folder tree and lists
   **every assignment folder** found, with a count of the files inside each - so a submission that's more
   than one file (an essay plus images, a deck plus a zipped asset pack) is fully visible, and a student
   or assignment with no submission shows up as such rather than being silently omitted.
3. Tick the folders you want (or "Select all visible") and click **Download selected**. Every file in a
   ticked folder is pulled down, one at a time - throttled, same discipline as every other request this
   app makes - into a local folder tree that mirrors the SharePoint one:
   `{DownloadRoot}\{Class}\{Student}\{Assignment}\{file}`.
4. Mark work in whatever desktop app you normally use. Double-clicking a downloaded row in the grid
   opens its local download folder in Explorer. Tick **Marked** to track progress across a marking
   session - this is local-only, never written back to SharePoint.
5. Click **Rescan** near/after a deadline. Files that changed since you downloaded them (a resubmission)
   are flagged `Changed since download`; files already downloaded and unchanged are skipped automatically
   on the next download pass (configurable).

## Why it's built this way

Same constraint as the project this was forked from: no Azure AD app registration is available, so this
can't use Microsoft Graph with a proper app registration. Instead it piggybacks on the user's own
interactive browser session - an embedded WebView2 control handles sign-in, and the app lifts the
resulting session cookies to drive the classic SharePoint REST API (`_api/web/...`) directly, the same
mechanism SharePoint's own web UI uses.

Every request - both the folder/file listing calls and the file **downloads** - is deliberately
throttled (configurable delay + jitter between calls, with backoff on 429/503 responses) and made one at
a time, never in parallel. This is a hard requirement, not a tuning knob: an earlier, faster version of
this kind of tool got the user's account temporarily suspended by IT for hitting SharePoint too
aggressively.

## Using it

- **Load [class name]** - navigates the embedded browser to the currently selected class site and starts
  sign-in; the button label always shows whichever class is currently selected in Settings. Once signed
  in, the scan starts automatically.
- **Settings** - choose which class to scan (an editable list - each entry is a course **code**, used to
  build the SharePoint URL, plus the course's full **title**, since codes for similar courses can look
  near-identical; both are required to add an entry), the throttle delay/jitter, the date format used to
  display "Modified" (default `dd/MM/yyyy HH:mm`), where downloaded files are saved (`Download to:`), and
  whether already-downloaded unchanged files are skipped on later downloads.
- **About** - shows the Exeter College logo, author/department credit, and the licence this app is
  released under.
- **Submitted Files tab** - one row per assignment folder, each showing how many files it contains
  (plus a placeholder row for any student or assignment with none - an assignment can also turn out to
  hold only resubmission-history subfolders, in which case the latest one is what's shown). Click a
  column header to sort by it (click again to reverse); Size and Status sort by their real value, not
  the displayed text. Filter by free text or by quick-filter checkboxes ("Not downloaded", "Changed since
  download", "Unmarked"). Tick rows, then **Download selected** to pull down every file in those folders;
  **Select all visible** / **Select none** act on whatever the current filter is showing. **Rescan**
  re-crawls SharePoint without restarting sign-in. **Open download folder** opens the configured
  destination in Explorer. Double-click a downloaded row to open that assignment's local download folder.

## Configuration

Settings are stored in `.config.json` next to the executable, created with defaults on first run.
Everything in it is also editable from the Settings window except the tenant root URL. Downloaded files'
status/marked flags are tracked per class in `.manifest.json` inside that class's folder under
`DownloadRoot` - never sent back to SharePoint.

## Logs

Every run writes a full timestamped log (every request made, every response received, every download
started/completed/failed, every error) to `log/run_yyyyMMdd_HHmmss.log` next to the executable.

## Requirements

- .NET 8 SDK
- Windows, with the WebView2 runtime (bundled with recent Windows/Edge installs)
- A Microsoft 365 account with access to the target SharePoint site

## Building and running

```
dotnet build
dotnet run --project MarkedWorkSharePoint
```

## Publishing a standalone exe

```
cd MarkedWorkSharePoint
dotnet publish -p:PublishProfile=FolderProfile
```

Produces a single self-contained `MarkedWorkSharePoint.exe` (no loose DLLs, icon, or logo file alongside
it - everything is embedded, including the .NET runtime) at:

```
MarkedWorkSharePoint\bin\Release\net8.0-windows\publish\win-x64\MarkedWorkSharePoint.exe
```

That one file can be copied anywhere and run on its own on a 64-bit Windows machine - no .NET install, no
other files needed. It's large (~160MB) because it carries its own runtime; this is expected for a
self-contained single-file publish.

## License

This project is licensed under the [Creative Commons Attribution-NonCommercial-ShareAlike 4.0
International (CC BY-NC-SA 4.0)](https://creativecommons.org/licenses/by-nc-sa/4.0/) license.

In short, you are free to share and adapt this work, provided you:

- **Attribute** - give appropriate credit and indicate if changes were made.
- **NonCommercial** - don't use it for commercial purposes.
- **ShareAlike** - distribute any derivative work under the same license.

See [LICENSE](LICENSE) for the full summary, or the link above for the complete legal text.

## Credit

Developed by Simon Rundell, Department of Cybersecurity and Digital Technologies, Exeter College.
