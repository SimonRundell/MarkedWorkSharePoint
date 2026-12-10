using MarkedWorkSharePoint.Config;

namespace MarkedWorkSharePoint;

/// <summary>
/// Modal settings dialog: which class site to scan (editable list), the throttle delay/jitter, the
/// date format, where downloaded files land locally, and whether unchanged files get re-downloaded.
/// Adapted from SharePointScraper's SettingsForm - the folder-structure picker (Working Files vs
/// Submitted Files) is gone, since this app only ever looks at Submitted Files; a download-destination
/// picker and a skip-unchanged toggle replace it. Edits the shared AppConfig instance and only saves it
/// on OK - Cancel just closes without touching the in-memory config.
/// </summary>
public class SettingsForm : Form
{
    private readonly AppConfig _config;
    private ComboBox _cboClass = null!;
    private TextBox _txtNewClassCode = null!;
    private TextBox _txtNewClassTitle = null!;
    private Button _btnAddClass = null!;
    private Button _btnRemoveClass = null!;
    private NumericUpDown _numDelay = null!;
    private NumericUpDown _numJitter = null!;
    private TextBox _txtDateFormat = null!;
    private TextBox _txtDownloadRoot = null!;
    private Button _btnBrowseDownloadRoot = null!;
    private CheckBox _chkSkipUnchanged = null!;

    public SettingsForm(AppConfig config)
    {
        _config = config;
        InitializeComponent();
        LoadFromConfig();
    }

    private void InitializeComponent()
    {
        Text = "Settings";
        Width = 1040;
        Height = 440;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Font;

        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            Padding = new Padding(12),
            AutoSize = true
        };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        _cboClass = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };
        _btnRemoveClass = new Button { Text = "Remove", AutoSize = true, Margin = new Padding(3, 3, 3, 3) };
        _btnRemoveClass.Click += (_, _) =>
        {
            if (_cboClass.SelectedItem is ClassEntry selected && _cboClass.Items.Count > 1)
                _cboClass.Items.Remove(selected);
        };

        // Both the code (what's actually used in the URL) and the full title (what tells two
        // similarly-coded courses apart) are required before "Add" does anything - see UpdateAddEnabled.
        _txtNewClassCode = new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };
        _txtNewClassTitle = new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };
        _btnAddClass = new Button { Text = "Add", AutoSize = true, Margin = new Padding(3, 3, 3, 3), Enabled = false };

        void UpdateAddEnabled() =>
            _btnAddClass.Enabled = _txtNewClassCode.Text.Trim().Length > 0 && _txtNewClassTitle.Text.Trim().Length > 0;
        _txtNewClassCode.TextChanged += (_, _) => UpdateAddEnabled();
        _txtNewClassTitle.TextChanged += (_, _) => UpdateAddEnabled();

        _btnAddClass.Click += (_, _) =>
        {
            var code = _txtNewClassCode.Text.Trim();
            var title = _txtNewClassTitle.Text.Trim();
            if (code.Length == 0 || title.Length == 0) return;
            if (_cboClass.Items.Cast<ClassEntry>().Any(c => c.Code.Equals(code, StringComparison.OrdinalIgnoreCase))) return;

            var entry = new ClassEntry { Code = code, Title = title };
            _cboClass.Items.Add(entry);
            _cboClass.SelectedItem = entry;
            _txtNewClassCode.Clear();
            _txtNewClassTitle.Clear();
            UpdateComboDropDownWidth();
        };

        _numDelay = new NumericUpDown { Minimum = 0, Maximum = 60000, Increment = 100, Width = 90, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 3, 3) };
        _numJitter = new NumericUpDown { Minimum = 0, Maximum = 60000, Increment = 100, Width = 90, Anchor = AnchorStyles.Left, Margin = new Padding(3, 6, 3, 3) };
        _txtDateFormat = new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };

        _txtDownloadRoot = new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };
        _btnBrowseDownloadRoot = new Button { Text = "Browse...", AutoSize = true, Margin = new Padding(3, 3, 3, 3) };
        _btnBrowseDownloadRoot.Click += (_, _) =>
        {
            using var dlg = new FolderBrowserDialog
            {
                Description = "Choose where downloaded submissions are saved",
                SelectedPath = Directory.Exists(_txtDownloadRoot.Text) ? _txtDownloadRoot.Text : ""
            };
            if (dlg.ShowDialog(this) == DialogResult.OK)
                _txtDownloadRoot.Text = dlg.SelectedPath;
        };

        _chkSkipUnchanged = new CheckBox { Text = "Skip files already downloaded and unchanged", AutoSize = true, Margin = new Padding(3, 6, 3, 3) };

        var row = 0;
        layout.Controls.Add(new Label { Text = "Class:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, row);
        layout.Controls.Add(_cboClass, 1, row);
        layout.Controls.Add(_btnRemoveClass, 2, row);
        row++;

        layout.Controls.Add(new Label { Text = "Add course code:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, row);
        layout.Controls.Add(_txtNewClassCode, 1, row);
        layout.Controls.Add(_btnAddClass, 2, row);
        layout.SetRowSpan(_btnAddClass, 2);
        row++;

        layout.Controls.Add(new Label { Text = "Add course title:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, row);
        layout.Controls.Add(_txtNewClassTitle, 1, row);
        row++;

        layout.Controls.Add(new Label { Text = "Delay ms:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, row);
        layout.Controls.Add(_numDelay, 1, row);
        row++;

        layout.Controls.Add(new Label { Text = "Jitter ms:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, row);
        layout.Controls.Add(_numJitter, 1, row);
        row++;

        layout.Controls.Add(new Label { Text = "Date format:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, row);
        layout.Controls.Add(_txtDateFormat, 1, row);
        layout.Controls.Add(new Label { Text = "e.g. dd/MM/yyyy HH:mm", AutoSize = true, ForeColor = SystemColors.GrayText, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 2, row);
        row++;

        layout.Controls.Add(new Label { Text = "Download to:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, row);
        layout.Controls.Add(_txtDownloadRoot, 1, row);
        layout.Controls.Add(_btnBrowseDownloadRoot, 2, row);
        row++;

        layout.Controls.Add(_chkSkipUnchanged, 1, row);
        row++;

        var btnOk = new Button { Text = "OK", DialogResult = DialogResult.OK, AutoSize = true };
        btnOk.Click += (_, _) => SaveToConfig();
        var btnCancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true };

        var buttonPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Padding = new Padding(8)
        };
        buttonPanel.Controls.Add(btnOk);
        buttonPanel.Controls.Add(btnCancel);

        Controls.Add(layout);
        Controls.Add(buttonPanel);
        AcceptButton = btnOk;
        CancelButton = btnCancel;
    }

    private void LoadFromConfig()
    {
        _cboClass.Items.AddRange(_config.Classes.ToArray());
        _cboClass.SelectedItem = _config.Classes.FirstOrDefault(c => c.Code == _config.SelectedClassName);
        if (_cboClass.SelectedItem == null && _cboClass.Items.Count > 0) _cboClass.SelectedIndex = 0;
        UpdateComboDropDownWidth();

        _numDelay.Value = _config.BaseDelayMs;
        _numJitter.Value = _config.JitterMs;
        _txtDateFormat.Text = _config.DateFormat;
        _txtDownloadRoot.Text = _config.DownloadRoot;
        _chkSkipUnchanged.Checked = _config.SkipUnchangedOnDownload;
    }

    /// <summary>Widens the dropdown (independent of the control's own closed-state width) to fit the
    /// longest "Code - Title" entry, so a long course title - the whole point of adding it - isn't cut
    /// off in the open list either.</summary>
    private void UpdateComboDropDownWidth()
    {
        var maxWidth = _cboClass.Width;
        foreach (var item in _cboClass.Items)
        {
            var textWidth = TextRenderer.MeasureText(item.ToString(), _cboClass.Font).Width + 25;
            if (textWidth > maxWidth) maxWidth = textWidth;
        }
        _cboClass.DropDownWidth = maxWidth;
    }

    private void SaveToConfig()
    {
        _config.Classes = _cboClass.Items.Cast<ClassEntry>().ToList();
        _config.SelectedClassName = (_cboClass.SelectedItem as ClassEntry)?.Code ?? _config.SelectedClassName;
        _config.BaseDelayMs = (int)_numDelay.Value;
        _config.JitterMs = (int)_numJitter.Value;
        _config.DateFormat = string.IsNullOrWhiteSpace(_txtDateFormat.Text) ? _config.DateFormat : _txtDateFormat.Text;
        _config.DownloadRoot = string.IsNullOrWhiteSpace(_txtDownloadRoot.Text) ? _config.DownloadRoot : _txtDownloadRoot.Text.Trim();
        _config.SkipUnchangedOnDownload = _chkSkipUnchanged.Checked;
        _config.Save();
    }
}
