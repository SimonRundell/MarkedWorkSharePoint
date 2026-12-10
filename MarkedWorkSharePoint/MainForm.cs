using System.ComponentModel;
using System.Diagnostics;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using MarkedWorkSharePoint.Config;
using MarkedWorkSharePoint.Models;
using MarkedWorkSharePoint.Services;

namespace MarkedWorkSharePoint;

public class MainForm : Form
{
    private readonly AppConfig _config;
    private readonly FileLogger _fileLogger = new();

    // The full set of records from the last scan - one per assignment folder. The grid is bound to a
    // separate BindingList that holds a filtered VIEW of the same SubmittedFolderRecord instances -
    // filtering never copies records, so a checkbox ticked while a filter is active still reflects back
    // onto _allRecords (same object).
    private List<SubmittedFolderRecord> _allRecords = new();
    private readonly BindingList<SubmittedFolderRecord> _visibleRecords = new();
    private string _sortColumn = "Student";
    private bool _sortAscending = true;

    private ManifestStore? _manifest;
    private SharePointClient? _client;
    private CancellationTokenSource? _signInPollCts;
    private CancellationTokenSource? _downloadCts;
    private bool _scanning;
    private bool _downloading;

    private WebView2 _webView = null!;
    private TabControl _tabs = null!;
    private TabPage _tabSignIn = null!;
    private TabPage _tabResults = null!;
    private Button _btnGoToSite = null!;
    private Button _btnSettings = null!;
    private Button _btnAbout = null!;
    private Label _lblStatus = null!;
    private ProgressBar _progressBar = null!;
    private Label _lblProgress = null!;

    private Label _lblSummary = null!;
    private TextBox _txtFilter = null!;
    private CheckBox _chkOnlyNotDownloaded = null!;
    private CheckBox _chkOnlyChanged = null!;
    private CheckBox _chkOnlyUnmarked = null!;
    private DataGridView _grid = null!;
    private Button _btnSelectAllVisible = null!;
    private Button _btnSelectNone = null!;
    private Button _btnDownloadSelected = null!;
    private Button _btnCancelDownload = null!;
    private Button _btnRescan = null!;
    private Button _btnOpenDownloadFolder = null!;

    public MainForm()
    {
        _config = AppConfig.Load();
        InitializeComponent();
        _grid.DataSource = _visibleRecords;
        UpdateGoToSiteButtonText();
        Log($"Logging full run detail to {_fileLogger.FilePath}");
        _ = InitWebViewAsync();
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        _downloadCts?.Cancel();
        _signInPollCts?.Cancel();
        _fileLogger.Dispose();
        base.OnFormClosed(e);
    }

    private void InitializeComponent()
    {
        AutoScaleMode = AutoScaleMode.Font;
        Text = "MarkedWorkSharePoint";
        Width = 1250;
        Height = 820;

        var appIcon = EmbeddedAssets.LoadIcon("MarkedWorkSharePoint.ico");
        if (appIcon != null) Icon = appIcon;

        var topPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(8),
            WrapContents = false
        };

        _btnGoToSite = new Button { Text = "Load", AutoSize = true, Margin = new Padding(3) };
        _btnGoToSite.Click += BtnGoToSite_Click;

        _btnSettings = new Button { Text = "Settings", AutoSize = true, Margin = new Padding(3) };
        _btnSettings.Click += BtnSettings_Click;

        _btnAbout = new Button { Text = "About", AutoSize = true, Margin = new Padding(3) };
        _btnAbout.Click += (_, _) =>
        {
            using var dlg = new AboutForm();
            dlg.ShowDialog(this);
        };

        _lblStatus = new Label { Text = "Not signed in.", AutoSize = true, Margin = new Padding(12, 8, 3, 3) };
        _progressBar = new ProgressBar { Width = 200, Margin = new Padding(12, 5, 3, 3) };
        _lblProgress = new Label { Text = "", AutoSize = true, Margin = new Padding(6, 8, 3, 3) };

        topPanel.Controls.Add(_btnGoToSite);
        topPanel.Controls.Add(_btnSettings);
        topPanel.Controls.Add(_btnAbout);
        topPanel.Controls.Add(_lblStatus);
        topPanel.Controls.Add(_progressBar);
        topPanel.Controls.Add(_lblProgress);

        _tabs = new TabControl { Dock = DockStyle.Fill };
        _tabSignIn = new TabPage("Sign in");
        _tabResults = new TabPage("Submitted Files");

        _webView = new WebView2 { Dock = DockStyle.Fill };
        _tabSignIn.Controls.Add(_webView);

        BuildResultsTab();

        _tabs.TabPages.Add(_tabSignIn);
        _tabs.TabPages.Add(_tabResults);

        Controls.Add(_tabs);
        Controls.Add(topPanel);
    }

    private void BuildResultsTab()
    {
        var container = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3 };
        container.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        container.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        container.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // --- Row 0: summary + filter bar ---
        var filterBar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = false, Padding = new Padding(8, 6, 8, 6) };

        _lblSummary = new Label { Text = "No scan yet.", AutoSize = true, Margin = new Padding(0, 6, 16, 3) };

        _txtFilter = new TextBox { Width = 220, Margin = new Padding(0, 3, 12, 3), PlaceholderText = "Filter by student/assignment/file..." };
        _txtFilter.TextChanged += (_, _) => ApplyFilter();

        _chkOnlyNotDownloaded = new CheckBox { Text = "Not downloaded", AutoSize = true, Margin = new Padding(0, 6, 12, 3) };
        _chkOnlyNotDownloaded.CheckedChanged += (_, _) => ApplyFilter();

        _chkOnlyChanged = new CheckBox { Text = "Changed since download", AutoSize = true, Margin = new Padding(0, 6, 12, 3) };
        _chkOnlyChanged.CheckedChanged += (_, _) => ApplyFilter();

        _chkOnlyUnmarked = new CheckBox { Text = "Unmarked", AutoSize = true, Margin = new Padding(0, 6, 12, 3) };
        _chkOnlyUnmarked.CheckedChanged += (_, _) => ApplyFilter();

        var summaryPanel = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = false, Padding = new Padding(8, 6, 8, 0) };
        summaryPanel.Controls.Add(_lblSummary);

        filterBar.Controls.Add(_txtFilter);
        filterBar.Controls.Add(_chkOnlyNotDownloaded);
        filterBar.Controls.Add(_chkOnlyChanged);
        filterBar.Controls.Add(_chkOnlyUnmarked);

        var topStack = new TableLayoutPanel { Dock = DockStyle.Top, ColumnCount = 1, AutoSize = true };
        topStack.Controls.Add(summaryPanel, 0, 0);
        topStack.Controls.Add(filterBar, 0, 1);

        // --- Row 1: grid ---
        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = false,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = true
        };
        BuildGridColumns();
        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            // A checkbox cell's edited value isn't committed to the bound property until the grid is
            // told to commit - without this, clicking a checkbox once requires a second click/Tab to
            // actually take effect.
            if (_grid.IsCurrentCellDirty) _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _grid.CellValueChanged += Grid_CellValueChanged;
        _grid.CellFormatting += Grid_CellFormatting;
        _grid.CellDoubleClick += Grid_CellDoubleClick;
        _grid.ColumnHeaderMouseClick += Grid_ColumnHeaderMouseClick;

        // --- Row 2: action bar ---
        var actionBar = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true, WrapContents = false, Padding = new Padding(8) };

        _btnSelectAllVisible = new Button { Text = "Select all visible", AutoSize = true, Margin = new Padding(3) };
        _btnSelectAllVisible.Click += (_, _) => SetSelectedForVisible(true);

        _btnSelectNone = new Button { Text = "Select none", AutoSize = true, Margin = new Padding(3) };
        _btnSelectNone.Click += (_, _) => SetSelectedForVisible(false);

        _btnDownloadSelected = new Button { Text = "Download selected", AutoSize = true, Margin = new Padding(3) };
        _btnDownloadSelected.Click += BtnDownloadSelected_Click;

        _btnCancelDownload = new Button { Text = "Cancel download", AutoSize = true, Margin = new Padding(3), Enabled = false };
        _btnCancelDownload.Click += (_, _) => _downloadCts?.Cancel();

        _btnRescan = new Button { Text = "Rescan", AutoSize = true, Margin = new Padding(3) };
        _btnRescan.Click += (_, _) => _ = RunScanAsync();

        _btnOpenDownloadFolder = new Button { Text = "Open download folder", AutoSize = true, Margin = new Padding(3) };
        _btnOpenDownloadFolder.Click += (_, _) =>
        {
            Directory.CreateDirectory(_config.DownloadRoot);
            Process.Start(new ProcessStartInfo(_config.DownloadRoot) { UseShellExecute = true });
        };

        actionBar.Controls.Add(_btnSelectAllVisible);
        actionBar.Controls.Add(_btnSelectNone);
        actionBar.Controls.Add(_btnDownloadSelected);
        actionBar.Controls.Add(_btnCancelDownload);
        actionBar.Controls.Add(_btnRescan);
        actionBar.Controls.Add(_btnOpenDownloadFolder);

        container.Controls.Add(topStack, 0, 0);
        container.Controls.Add(_grid, 0, 1);
        container.Controls.Add(actionBar, 0, 2);

        _tabResults.Controls.Add(container);
    }

    private void BuildGridColumns()
    {
        _grid.Columns.Add(new DataGridViewCheckBoxColumn
        {
            Name = "Selected",
            DataPropertyName = nameof(SubmittedFolderRecord.Selected),
            HeaderText = "",
            Width = 30,
            SortMode = DataGridViewColumnSortMode.NotSortable
        });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Student", DataPropertyName = nameof(SubmittedFolderRecord.Student), HeaderText = "Student", ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Assignment", DataPropertyName = nameof(SubmittedFolderRecord.AssignmentDisplay), HeaderText = "Assignment", ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "FileCountDisplay", DataPropertyName = nameof(SubmittedFolderRecord.FileCountDisplay), HeaderText = "Files", ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "LastModifiedUtc", DataPropertyName = nameof(SubmittedFolderRecord.LastModifiedUtc), HeaderText = "Modified", ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "SizeDisplay", DataPropertyName = nameof(SubmittedFolderRecord.SizeDisplay), HeaderText = "Size", ReadOnly = true });
        _grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "StatusDisplay", DataPropertyName = nameof(SubmittedFolderRecord.StatusDisplay), HeaderText = "Status", ReadOnly = true });
        _grid.Columns.Add(new DataGridViewCheckBoxColumn { Name = "Marked", DataPropertyName = nameof(SubmittedFolderRecord.Marked), HeaderText = "Marked", Width = 55 });

        // BindingList<T> doesn't support the grid's own automatic sort (it would throw on header click),
        // so every sortable column is Programmatic - Grid_ColumnHeaderMouseClick drives the actual
        // re-ordering by re-running ApplyFilter with _sortColumn/_sortAscending.
        foreach (DataGridViewColumn column in _grid.Columns)
        {
            if (column.SortMode != DataGridViewColumnSortMode.NotSortable)
                column.SortMode = DataGridViewColumnSortMode.Programmatic;
        }
    }

    private void Grid_ColumnHeaderMouseClick(object? sender, DataGridViewCellMouseEventArgs e)
    {
        var column = _grid.Columns[e.ColumnIndex];
        if (column.SortMode == DataGridViewColumnSortMode.NotSortable) return;

        if (_sortColumn == column.Name) _sortAscending = !_sortAscending;
        else { _sortColumn = column.Name; _sortAscending = true; }

        foreach (DataGridViewColumn col in _grid.Columns) col.HeaderCell.SortGlyphDirection = SortOrder.None;
        column.HeaderCell.SortGlyphDirection = _sortAscending ? SortOrder.Ascending : SortOrder.Descending;

        ApplyFilter();
    }

    /// <summary>Orders the (already filtered) set of records by whichever column was last clicked.
    /// Everything but Student/Assignment sorts on the record's real underlying value, not its display
    /// string (e.g. Size sorts by SizeBytes, not the "1.2 MB" text) - then ties break by Student then
    /// Assignment so same-value rows still land in a stable, readable order.</summary>
    private IEnumerable<SubmittedFolderRecord> OrderRecords(IEnumerable<SubmittedFolderRecord> source)
    {
        Func<SubmittedFolderRecord, IComparable> keySelector = _sortColumn switch
        {
            "Student" => r => r.Student,
            "Assignment" => r => r.Assignment,
            "FileCountDisplay" => r => r.Files.Count,
            "LastModifiedUtc" => r => r.LastModifiedUtc ?? DateTime.MinValue,
            "SizeDisplay" => r => r.SizeBytes,
            "StatusDisplay" => r => (int)r.Status,
            "Marked" => r => r.Marked,
            _ => r => r.Student
        };

        var ordered = _sortAscending ? source.OrderBy(keySelector) : source.OrderByDescending(keySelector);
        return _sortColumn == "Student" ? ordered : ordered.ThenBy(r => r.Student).ThenBy(r => r.Assignment);
    }

    /// <summary>Pulls the current cookie jar for the given URL from WebView2, fresh, every time it's called.</summary>
    private async Task<string> GetCookieHeaderAsync(string url)
    {
        var cookies = await _webView.CoreWebView2.CookieManager.GetCookiesAsync(url);
        return string.Join("; ", cookies.Select(c => $"{c.Name}={c.Value}"));
    }

    private async Task InitWebViewAsync()
    {
        await _webView.EnsureCoreWebView2Async();
        Log("WebView2 ready. Click 'Load' to sign in.");
    }

    private void BtnSettings_Click(object? sender, EventArgs e)
    {
        using var dlg = new SettingsForm(_config);
        dlg.ShowDialog(this);
        UpdateGoToSiteButtonText();
        _grid.Refresh(); // picks up a changed date format immediately rather than waiting for the next scan
    }

    private void UpdateGoToSiteButtonText() => _btnGoToSite.Text = $"Load {_config.SelectedClassName}";

    /// <summary>Formats LastModifiedUtc for display using the configurable date format, converted to
    /// local time. Done here rather than baked into the model so changing the format in Settings takes
    /// effect immediately without needing a fresh scan.</summary>
    private void Grid_CellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        var column = _grid.Columns[e.ColumnIndex].Name;
        if (column == "LastModifiedUtc" && e.Value is DateTime dt)
        {
            e.Value = dt.ToLocalTime().ToString(_config.DateFormat);
            e.FormattingApplied = true;
        }
    }

    /// <summary>Colours a row by its status (and greys out/disables placeholder "(no files found)"
    /// rows) so a scan of the grid alone surfaces what needs attention before anything is downloaded.</summary>
    private void Grid_RowPrePaint()
    {
        foreach (DataGridViewRow row in _grid.Rows)
        {
            if (row.DataBoundItem is not SubmittedFolderRecord record) continue;

            if (record.IsPlaceholder)
            {
                row.DefaultCellStyle.ForeColor = SystemColors.GrayText;
                row.DefaultCellStyle.Font = new Font(_grid.Font, FontStyle.Italic);
                ((DataGridViewCheckBoxCell)row.Cells["Selected"]).ReadOnly = true;
                ((DataGridViewCheckBoxCell)row.Cells["Marked"]).ReadOnly = true;
                continue;
            }

            row.DefaultCellStyle.Font = _grid.Font;
            row.DefaultCellStyle.ForeColor = record.Status switch
            {
                DownloadState.ChangedSinceDownload => Color.DarkOrange,
                DownloadState.DownloadFailed => Color.Firebrick,
                DownloadState.Downloaded => Color.DarkGreen,
                DownloadState.PartiallyDownloaded => Color.DarkGoldenrod,
                _ => _grid.ForeColor
            };
        }
    }

    private void Grid_CellValueChanged(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.RowIndex >= _visibleRecords.Count) return;
        var column = _grid.Columns[e.ColumnIndex].Name;
        var record = _visibleRecords[e.RowIndex];

        if (column == "Marked")
        {
            _manifest?.SetFolderMarked(record.ServerRelativeUrl, record.Marked);
            if (_chkOnlyUnmarked.Checked) ApplyFilter(); // a just-ticked row should drop out of the "Unmarked" filter
        }

        Grid_RowPrePaint();
    }

    /// <summary>Double-clicking a downloaded row opens that assignment folder's local download
    /// destination in Explorer - a folder can hold several files, so there's no single "the" file to
    /// open any more.</summary>
    private void Grid_CellDoubleClick(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.RowIndex >= _visibleRecords.Count) return;
        var record = _visibleRecords[e.RowIndex];
        if (record.IsPlaceholder || string.IsNullOrEmpty(record.LocalFolderPath) || !Directory.Exists(record.LocalFolderPath)) return;

        Process.Start(new ProcessStartInfo(record.LocalFolderPath) { UseShellExecute = true });
    }

    private void BtnGoToSite_Click(object? sender, EventArgs e)
    {
        if (_webView.CoreWebView2 == null) return;
        _webView.CoreWebView2.Navigate(_config.BaseSiteUrl);
        _tabs.SelectedTab = _tabSignIn;
        _lblStatus.Text = "Sign in - scan starts automatically once signed in.";

        _signInPollCts?.Cancel();
        _signInPollCts = new CancellationTokenSource();
        _ = PollForSignInAsync(_signInPollCts.Token);
    }

    /// <summary>
    /// Polls once a second for up to 2 minutes for the WebView2 page to be sitting on the target
    /// site's own host (not login.microsoftonline.com/ADFS) with a FedAuth session cookie present,
    /// then starts the scan itself. Polling instead of relying on a single NavigationCompleted check:
    /// that event isn't guaranteed to fire again after the final landing (SSO's last hop can be
    /// client-side routing with no further top-level navigation), and even when it does fire, FedAuth
    /// isn't guaranteed to be set yet at that exact instant. Carried over from SharePointScraper.
    /// </summary>
    private async Task PollForSignInAsync(CancellationToken ct)
    {
        var baseSiteUrl = _config.BaseSiteUrl;
        if (!Uri.TryCreate(baseSiteUrl, UriKind.Absolute, out var targetUri)) return;

        try
        {
            for (var i = 0; i < 120; i++)
            {
                await Task.Delay(1000, ct);
                if (_scanning || _webView.CoreWebView2 == null) continue;
                if (!Uri.TryCreate(_webView.CoreWebView2.Source, UriKind.Absolute, out var currentUri)) continue;
                if (!string.Equals(currentUri.Host, targetUri.Host, StringComparison.OrdinalIgnoreCase)) continue;

                var cookies = await _webView.CoreWebView2.CookieManager.GetCookiesAsync(baseSiteUrl);
                if (!cookies.Any(c => c.Name == "FedAuth")) continue;

                Log("Auto-detected sign-in complete (site host + FedAuth cookie) - starting scan automatically.");
                await RunScanAsync();
                return;
            }

            Log("Gave up waiting for sign-in after 2 minutes - click 'Load' again once signed in to retry.");
        }
        catch (OperationCanceledException)
        {
            // superseded by a newer "Load" click
        }
    }

    private async Task RunScanAsync()
    {
        if (_scanning || _downloading || _webView.CoreWebView2 == null) return;
        _scanning = true;
        SetBusyUi(true, "Scanning...");

        try
        {
            var initialCookies = await _webView.CoreWebView2.CookieManager.GetCookiesAsync(_config.BaseSiteUrl);
            if (initialCookies.Count == 0)
            {
                Log("No cookies found for that site - make sure you've signed in on the 'Sign in' tab first.");
                _lblStatus.Text = "Not signed in.";
                return;
            }

            var userAgent = _webView.CoreWebView2.Settings.UserAgent;
            _client = new SharePointClient(() => GetCookieHeaderAsync(_config.BaseSiteUrl), userAgent, _config, Log);
            _manifest = new ManifestStore(_config.DownloadRoot, _config.SelectedClassName);

            using var cts = new CancellationTokenSource();
            var results = await _client.CrawlAsync(_config.BaseSiteUrl, _config.RootFolderServerRelativeUrl, cts.Token, OnScanProgress);

            _manifest.Apply(results);
            _allRecords = results.OrderBy(r => r.Student).ThenBy(r => r.Assignment).ToList();
            ApplyFilter();

            var students = _allRecords.Select(r => r.Student).Distinct().Count();
            var noSubmission = _allRecords.GroupBy(r => r.Student).Count(g => g.All(r => r.IsPlaceholder));
            var folders = _allRecords.Count(r => !r.IsPlaceholder);
            var files = _allRecords.Where(r => !r.IsPlaceholder).Sum(r => r.Files.Count);

            Log($"Done. {folders} assignment folders with files ({files} files) across {students} students " +
                $"({noSubmission} with no submission at all). {_client.RequestCount} requests made.");
            _lblStatus.Text = "Loaded.";
        }
        catch (OperationCanceledException)
        {
            Log("Scan cancelled.");
            _lblStatus.Text = "Cancelled.";
        }
        catch (Exception ex)
        {
            Log($"ERROR: {ex.Message}");
            _lblStatus.Text = "Error - see log.";
            MessageBox.Show(this, ex.Message, "Scan failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            SetBusyUi(false, _lblStatus.Text);
            _tabs.SelectedTab = _tabResults;
            _scanning = false;
        }
    }

    private void OnScanProgress(int done, int total)
    {
        _progressBar.Maximum = Math.Max(total, 1);
        _progressBar.Value = Math.Min(done, _progressBar.Maximum);
        _lblProgress.Text = $"{done} / {total} students";
    }

    private async void BtnDownloadSelected_Click(object? sender, EventArgs e)
    {
        if (_scanning || _downloading) return;
        if (_client == null || _manifest == null)
        {
            MessageBox.Show(this, "Run a scan first.", "Nothing to download", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        var selected = _allRecords.Where(r => r.Selected && !r.IsPlaceholder).ToList();
        if (selected.Count == 0)
        {
            MessageBox.Show(this, "Tick the folders you want to download first.", "Nothing selected", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        _downloading = true;
        SetBusyUi(true, "Downloading...");
        _btnCancelDownload.Enabled = true;
        _downloadCts = new CancellationTokenSource();

        var queue = new DownloadQueue(_client, _config, _manifest, Log);
        queue.Progress += (_, args) =>
        {
            _progressBar.Maximum = Math.Max(args.Total, 1);
            _progressBar.Value = Math.Min(args.Done, _progressBar.Maximum);
            _lblProgress.Text = args.CurrentFileName.Length > 0
                ? $"{args.Done} / {args.Total} - {args.CurrentFileName}"
                : $"{args.Done} / {args.Total}";
        };

        try
        {
            var (succeeded, failed, skipped) = await queue.RunAsync(selected, _downloadCts.Token);
            Log($"Download complete: {succeeded} downloaded, {skipped} skipped (unchanged), {failed} failed.");
            _lblStatus.Text = "Download complete.";
            Grid_RowPrePaint();

            var message = $"{succeeded} downloaded, {skipped} skipped (already downloaded, unchanged), {failed} failed.";
            MessageBox.Show(this, message, "Download complete",
                MessageBoxButtons.OK, failed > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }
        catch (OperationCanceledException)
        {
            Log("Download cancelled by user.");
            _lblStatus.Text = "Download cancelled.";
            Grid_RowPrePaint();
        }
        catch (Exception ex)
        {
            Log($"ERROR during download: {ex.Message}");
            MessageBox.Show(this, ex.Message, "Download failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            _btnCancelDownload.Enabled = false;
            SetBusyUi(false, _lblStatus.Text);
            _downloading = false;
        }
    }

    /// <summary>Enables/disables the controls that shouldn't be touched mid-scan or mid-download, and
    /// drives the shared status label/progress bar/cursor - scans and downloads never run concurrently.</summary>
    private void SetBusyUi(bool busy, string statusText)
    {
        Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
        _lblStatus.Text = statusText;
        if (!busy) { _progressBar.Value = 0; _lblProgress.Text = ""; }

        _btnGoToSite.Enabled = !busy;
        _btnRescan.Enabled = !busy;
        _btnDownloadSelected.Enabled = !busy;
        _btnSelectAllVisible.Enabled = !busy;
        _btnSelectNone.Enabled = !busy;
    }

    private void SetSelectedForVisible(bool selected)
    {
        foreach (var r in _visibleRecords.Where(r => !r.IsPlaceholder))
            r.Selected = selected;
    }

    /// <summary>Rebuilds the grid's bound list from _allRecords according to the free-text filter and
    /// the quick-filter checkboxes. Never copies records - the same SubmittedFolderRecord instances are
    /// shown or hidden, so Selected/Marked state (and live download-status updates) survive a filter
    /// change untouched.</summary>
    private void ApplyFilter()
    {
        var text = _txtFilter.Text.Trim();
        IEnumerable<SubmittedFolderRecord> query = _allRecords;

        if (text.Length > 0)
        {
            query = query.Where(r =>
                r.Student.Contains(text, StringComparison.OrdinalIgnoreCase) ||
                r.Assignment.Contains(text, StringComparison.OrdinalIgnoreCase) ||
                r.Files.Any(f => f.FileName.Contains(text, StringComparison.OrdinalIgnoreCase)));
        }

        if (_chkOnlyNotDownloaded.Checked)
            query = query.Where(r => r.IsPlaceholder || r.Status == DownloadState.NotDownloaded);

        if (_chkOnlyChanged.Checked)
            query = query.Where(r => r.IsPlaceholder || r.Status == DownloadState.ChangedSinceDownload);

        if (_chkOnlyUnmarked.Checked)
            query = query.Where(r => r.IsPlaceholder || !r.Marked);

        _visibleRecords.RaiseListChangedEvents = false;
        _visibleRecords.Clear();
        foreach (var r in OrderRecords(query)) _visibleRecords.Add(r);
        _visibleRecords.RaiseListChangedEvents = true;
        _visibleRecords.ResetBindings();

        UpdateSummary();
        Grid_RowPrePaint();
    }

    private void UpdateSummary()
    {
        var students = _allRecords.Select(r => r.Student).Distinct().Count();
        var noSubmission = _allRecords.GroupBy(r => r.Student).Count(g => g.All(r => r.IsPlaceholder));
        var folders = _allRecords.Count(r => !r.IsPlaceholder);
        var emptyFolders = _allRecords.Count(r => r.IsPlaceholder);
        var files = _allRecords.Where(r => !r.IsPlaceholder).Sum(r => r.Files.Count);
        var totalBytes = _allRecords.Where(r => !r.IsPlaceholder).Sum(r => r.SizeBytes);
        var shown = _visibleRecords.Count(r => !r.IsPlaceholder);

        _lblSummary.Text = students == 0
            ? "No scan yet."
            : $"{students} students, {noSubmission} with no submission at all, {folders} assignment folders with files " +
              $"({emptyFolders} empty), {files} files, {FormatBytes(totalBytes)} total" +
              (shown != folders ? $"  -  showing {shown} (filtered)" : "");
    }

    private static string FormatBytes(long bytes)
    {
        string[] units = { "B", "KB", "MB", "GB" };
        double size = bytes;
        var unit = 0;
        while (size >= 1024 && unit < units.Length - 1) { size /= 1024; unit++; }
        return unit == 0 ? $"{bytes} B" : $"{size:F1} {units[unit]}";
    }

    private void Log(string message) => _fileLogger.WriteLine(message);
}
