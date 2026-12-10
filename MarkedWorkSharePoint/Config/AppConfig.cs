using System.Text.Json;

namespace MarkedWorkSharePoint.Config;

/// <summary>Settings loaded from .config.json next to the executable. Created with defaults on first run.
/// Unlike SharePointScraper (the app this was forked from), there is no folder-structure picker here -
/// this app only ever looks at "Student Work/Submitted Files", never "Working Files".</summary>
public class AppConfig
{
    /// <summary>This app never looks anywhere but Submitted Files - see RootFolderServerRelativeUrl.</summary>
    public const string RootFolderSuffix = "Student Work/Submitted Files";

    public string TenantRootUrl { get; set; } = "https://adexecollacuk.sharepoint.com";

    /// <summary>Code + full course title per class site - see ClassEntry. SelectedClassName below is
    /// always a Code from this list, never a Title (the Code is what's actually used in the URL).</summary>
    public List<ClassEntry> Classes { get; set; } = new()
    {
        new ClassEntry { Code = "U2FTUCO06A" },
        new ClassEntry { Code = "U2FTUCO06B" }
    };

    public string SelectedClassName { get; set; } = "U2FTUCO06A";
    public int BaseDelayMs { get; set; } = 200;
    public int JitterMs { get; set; } = 300;
    public int MaxRetries { get; set; } = 5;

    /// <summary>.NET custom date/time format string used to display LastModified in the grid.
    /// Default matches the Europe/London (en-GB) convention: dd/MM/yyyy, 24-hour clock.</summary>
    public string DateFormat { get; set; } = "dd/MM/yyyy HH:mm";

    /// <summary>Local folder downloaded submissions are written under, structured as
    /// {DownloadRoot}\{ClassName}\{Student}\{Assignment}\{file}. Also where this class's
    /// .manifest.json (download/marking state) lives - see Services/ManifestStore.cs.</summary>
    public string DownloadRoot { get; set; } =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "MarkedWorkSharePoint");

    /// <summary>When true (default), "Download selected" skips a file that's already been downloaded and
    /// whose SharePoint size/modified-time haven't changed since - only new or changed (resubmitted)
    /// files, or files explicitly re-selected after a failure, actually hit the network.</summary>
    public bool SkipUnchangedOnDownload { get; set; } = true;

    /// <summary>Built from TenantRootUrl + SelectedClassName - not stored directly, so it's always
    /// in sync with whichever class is currently selected in Settings.</summary>
    public string BaseSiteUrl => $"{TenantRootUrl}/sites/{SelectedClassName}";

    /// <summary>Built from SelectedClassName + the fixed Submitted Files suffix - see RootFolderSuffix.</summary>
    public string RootFolderServerRelativeUrl => $"/sites/{SelectedClassName}/{RootFolderSuffix}";

    private static readonly string ConfigPath = Path.Combine(AppContext.BaseDirectory, ".config.json");

    public static AppConfig Load()
    {
        if (!File.Exists(ConfigPath))
        {
            var defaults = new AppConfig();
            defaults.Save();
            return defaults;
        }

        var json = File.ReadAllText(ConfigPath);
        var config = JsonSerializer.Deserialize<AppConfig>(json) ?? new AppConfig();

        // Migrate an older .config.json's code-only "ClassNames" list (no Title field existed yet) into
        // Classes, so upgrading this app doesn't silently drop a teacher's already-configured class list.
        if (config.Classes.Count == 0)
        {
            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.TryGetProperty("ClassNames", out var namesEl) && namesEl.ValueKind == JsonValueKind.Array)
            {
                config.Classes = namesEl.EnumerateArray()
                    .Select(e => e.GetString())
                    .Where(s => !string.IsNullOrWhiteSpace(s))
                    .Select(s => new ClassEntry { Code = s! })
                    .ToList();
            }
        }

        if (config.Classes.Count == 0)
        {
            config.Classes = new() { new ClassEntry { Code = "U2FTUCO06A" }, new ClassEntry { Code = "U2FTUCO06B" } };
        }

        return config;
    }

    public void Save()
    {
        var json = JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(ConfigPath, json);
    }
}
