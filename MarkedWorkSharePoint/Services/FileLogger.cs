namespace MarkedWorkSharePoint.Services;

/// <summary>
/// Writes every log line to a fresh timestamped file under a "log" folder next to the executable, one
/// file per run. Since every run needs a fresh 2FA sign-in, a run's full log (every request URL, cookie
/// names, diagnostic headers, raw response bodies, every download started/completed/failed) can be read
/// straight off disk afterwards instead of relying on the on-screen log being copied and pasted back.
/// Carried over unchanged from SharePointScraper, the app this was forked from.
/// </summary>
public class FileLogger : IDisposable
{
    private readonly StreamWriter _writer;

    public string FilePath { get; }

    public FileLogger()
    {
        var dir = Path.Combine(AppContext.BaseDirectory, "log");
        Directory.CreateDirectory(dir);
        FilePath = Path.Combine(dir, $"run_{DateTime.Now:yyyyMMdd_HHmmss}.log");
        _writer = new StreamWriter(FilePath, append: false) { AutoFlush = true };
    }

    public void WriteLine(string message) => _writer.WriteLine($"{DateTime.Now:HH:mm:ss.fff} {message}");

    public void Dispose() => _writer.Dispose();
}
