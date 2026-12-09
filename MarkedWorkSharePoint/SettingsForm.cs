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
    private TextBox _txtNewClass = null!;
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
        Width = 640;
        Height = 400;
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
            if (_cboClass.SelectedItem is string selected && _cboClass.Items.Count > 1)
                _cboClass.Items.Remove(selected);
        };

        _txtNewClass = new TextBox { Anchor = AnchorStyles.Left | AnchorStyles.Right, Margin = new Padding(3, 6, 3, 3) };
        _btnAddClass = new Button { Text = "Add", AutoSize = true, Margin = new Padding(3, 3, 3, 3) };
        _btnAddClass.Click += (_, _) =>
        {
            var name = _txtNewClass.Text.Trim();
            if (name.Length == 0 || _cboClass.Items.Contains(name)) return;
            _cboClass.Items.Add(name);
            _cboClass.SelectedItem = name;
            _txtNewClass.Clear();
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

        layout.Controls.Add(new Label { Text = "Add class:", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 9, 3, 3) }, 0, row);
        layout.Controls.Add(_txtNewClass, 1, row);
        layout.Controls.Add(_btnAddClass, 2, row);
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
        _cboClass.Items.AddRange(_config.ClassNames.ToArray());
        _cboClass.SelectedItem = _config.SelectedClassName;
        if (_cboClass.SelectedItem == null && _cboClass.Items.Count > 0) _cboClass.SelectedIndex = 0;

        _numDelay.Value = _config.BaseDelayMs;
        _numJitter.Value = _config.JitterMs;
        _txtDateFormat.Text = _config.DateFormat;
        _txtDownloadRoot.Text = _config.DownloadRoot;
        _chkSkipUnchanged.Checked = _config.SkipUnchangedOnDownload;
    }

    private void SaveToConfig()
    {
        _config.ClassNames = _cboClass.Items.Cast<string>().ToList();
        _config.SelectedClassName = _cboClass.SelectedItem as string ?? _config.SelectedClassName;
        _config.BaseDelayMs = (int)_numDelay.Value;
        _config.JitterMs = (int)_numJitter.Value;
        _config.DateFormat = string.IsNullOrWhiteSpace(_txtDateFormat.Text) ? _config.DateFormat : _txtDateFormat.Text;
        _config.DownloadRoot = string.IsNullOrWhiteSpace(_txtDownloadRoot.Text) ? _config.DownloadRoot : _txtDownloadRoot.Text.Trim();
        _config.SkipUnchangedOnDownload = _chkSkipUnchanged.Checked;
        _config.Save();
    }
}
