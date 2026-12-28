using System.Text;
using System.Text.RegularExpressions;

namespace SmartMailboxCopy;

public enum LogLevel { Debug, Info, Warn, Error }

/// <summary>
/// Logging for a run, to the screen and to files, all written as it happens (so a crash or kill loses nothing):
///   logs/run-&lt;time&gt;.log         everything, including a Debug trace of every request (method, path, status, time)
///   logs/run-&lt;time&gt;.errors.log  only warnings and errors, with full exception details
///   reports/copy-&lt;time&gt;.md      the readable summary (Info and above), saved at the end
/// The screen shows Info and above (Warn yellow, Error red); pass verbose to show the Debug trace on screen too.
/// Anything registered with <see cref="Hide"/> (addresses, client secrets) is replaced before it reaches any output.
/// Mail content (subjects, addresses, attachment names) and folder names are never logged.
/// </summary>
public sealed class RunLog
{
    private static readonly Regex FilterValue = new(@"eq '[^']*'", RegexOptions.Compiled);

    private readonly StringBuilder _report = new();
    private readonly List<string> _hidden = new();
    private readonly string _root;
    private readonly object _lock = new();
    private readonly string _stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss");
    private readonly DateTime _started = DateTime.Now;
    private readonly bool _verbose;
    private int _warnings, _errors;

    public RunLog(bool verbose = false)
    {
        _verbose = verbose;
        _root = AppData.Root;
        Directory.CreateDirectory(Path.Combine(_root, "logs"));
        Directory.CreateDirectory(Path.Combine(_root, "reports"));
        FullLogPath = Path.Combine(_root, "logs", $"run-{_stamp}.log");
        ErrorLogPath = Path.Combine(_root, "logs", $"run-{_stamp}.errors.log");
        ItemsPath = Path.Combine(_root, "logs", $"items-{_stamp}.csv");
    }

    /// <summary>Raised for every line (after redaction), for a UI to display. May be raised from any thread.</summary>
    public event Action<LogLevel, string>? Entry;

    public string FullLogPath { get; }
    /// <summary>One row per item the copy handled (copied, skipped or failed): folder position, opaque item id, result. No subjects, addresses or names.</summary>
    public string ItemsPath { get; }
    /// <summary>
    /// Which mailbox of a batch the following lines and item rows belong to ("3"); empty for a single copy. It follows the running work (not the whole
    /// log), so several mailboxes copied at the same time each keep their own number. Lines carry it as a "[#3]" tag.
    /// </summary>
    public string Context { get => _context.Value ?? ""; set => _context.Value = value; }
    private readonly AsyncLocal<string> _context = new();
    private StreamWriter? _items;
    public string ErrorLogPath { get; }
    public int Warnings => _warnings;
    public int Errors => _errors;

    private readonly HashSet<string> _hiddenSet = new(StringComparer.OrdinalIgnoreCase);
    private Regex? _hiddenRegex;   // rebuilt lazily when the hidden values change

    /// <summary>Values (addresses, secrets) replaced by "&lt;hidden&gt;" in every output. Repeats are ignored.</summary>
    public void Hide(params string?[] values)
    {
        lock (_lock)
            foreach (var v in values)
                if (!string.IsNullOrWhiteSpace(v) && v.Length > 3 && _hiddenSet.Add(v)) { _hidden.Add(v); _hiddenRegex = null; }
    }

    /// <summary>One pass over the text however many values are hidden (a big batch hides two addresses per mailbox). Longest values first, so a short one cannot cut a longer one in half.</summary>
    public string Clean(string text)
    {
        Regex? rx;
        lock (_lock)
        {
            if (_hidden.Count == 0) return text;
            rx = _hiddenRegex ??= new Regex(string.Join("|", _hidden.OrderByDescending(h => h.Length).Select(Regex.Escape)), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        }
        return rx.Replace(text, "<hidden>");
    }

    /// <summary>Removes folder names from request URLs (they appear in $filter values).</summary>
    public static string RedactUrl(string url) => FilterValue.Replace(url, "eq '<name>'");

    public void Debug(string message) => Write(LogLevel.Debug, message, null);
    public void Info(string message) => Write(LogLevel.Info, message, null);
    public void Warn(string message) => Write(LogLevel.Warn, message, null);
    public void Error(string message, Exception? ex = null) => Write(LogLevel.Error, message, ex);

    private void Write(LogLevel level, string message, Exception? ex)
    {
        var text = Clean(message);
        var ctx = Context;
        if (ctx != "") { var lead = text.Length - text.TrimStart('\n').Length; text = text[..lead] + $"[#{ctx}] " + text[lead..]; }
        // a refused sign-in: its message says everything, while the full text adds pages of response headers and cookies
        var detail = ex is null or Microsoft.Identity.Client.MsalServiceException ? "" : Clean(ex.ToString());
        var now = DateTime.Now;
        var tag = level switch { LogLevel.Debug => "DEBUG", LogLevel.Info => "INFO ", LogLevel.Warn => "WARN ", _ => "ERROR" };
        var line = $"{now:yyyy-MM-dd HH:mm:ss.fff} +{(now - _started).TotalSeconds,8:0.0}s {tag} [t{Environment.CurrentManagedThreadId}] {text}";

        lock (_lock)
        {
            if (level == LogLevel.Warn) _warnings++;
            if (level == LogLevel.Error) _errors++;
            if (level >= LogLevel.Info) _report.AppendLine(level == LogLevel.Info ? text : $"{tag.Trim()}: {text}");

            if (level >= LogLevel.Info || _verbose)
            {
                var old = Console.ForegroundColor;
                if (level == LogLevel.Warn) Console.ForegroundColor = ConsoleColor.Yellow;
                else if (level == LogLevel.Error) Console.ForegroundColor = ConsoleColor.Red;
                else if (level == LogLevel.Debug) Console.ForegroundColor = ConsoleColor.DarkGray;
                Console.WriteLine(level >= LogLevel.Warn ? $"{tag.Trim()}: {text}" : text);
                if (detail != "") Console.WriteLine(detail);
                Console.ForegroundColor = old;
            }
            try
            {
                var full = line + Environment.NewLine + (detail == "" ? "" : detail + Environment.NewLine);
                (_fullWriter ??= OpenWriter(FullLogPath)).Write(full);
                if (level >= LogLevel.Warn) (_errorWriter ??= OpenWriter(ErrorLogPath)).Write(full);
            }
            catch { /* logging must never stop a copy */ }
        }
        // The trace of every request (Debug) goes to the file only: a screen only needs Info and above, and a UI queue full of trace lines pushes the real ones out.
        if (level >= LogLevel.Info)
            try { Entry?.Invoke(level, detail == "" ? text : text + Environment.NewLine + detail); } catch { /* a UI problem must never stop a copy */ }
    }

    // The log files stay open between lines (flushed after each one, so a crash loses nothing) instead of being reopened for every line.
    private StreamWriter? _fullWriter, _errorWriter;
    private static StreamWriter OpenWriter(string path) =>
        new(new FileStream(path, FileMode.Append, FileAccess.Write, FileShare.ReadWrite), new UTF8Encoding(false)) { AutoFlush = true };

    /// <summary>Deletes log and item-list files older than the given number of days (0 keeps everything). Reports and resume records are never touched.</summary>
    public static int Prune(int days)
    {
        if (days <= 0) return 0;
        var removed = 0;
        try
        {
            var dir = Path.Combine(AppData.Root, "logs");
            if (!Directory.Exists(dir)) return 0;
            foreach (var file in Directory.EnumerateFiles(dir).Where(f => Path.GetFileName(f) is var n && (n.StartsWith("run-") || n.StartsWith("items-")) && File.GetLastWriteTime(f) < DateTime.Now.AddDays(-days)))
                try { File.Delete(file); removed++; } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        catch (IOException) { }
        return removed;
    }

    /// <summary>Appends one row to the item list. Cheap (one small write), and flushed at once so a crash loses nothing.</summary>
    public void Item(string folder, string itemId, string result, string detail = "")
    {
        lock (_lock)
        {
            try
            {
                if (_items == null)
                {
                    var isNew = !File.Exists(ItemsPath) || new FileInfo(ItemsPath).Length == 0;   // decide before the writer exists: switching AutoFlush on writes the encoding marker at once
                    _items = new StreamWriter(new FileStream(ItemsPath, FileMode.Append, FileAccess.Write, FileShare.ReadWrite), new UTF8Encoding(true)) { AutoFlush = true };
                    if (isNew) _items.WriteLine("time,mailbox,folder,item id,result,detail");
                }
                string Q(string v) => "\"" + Clean(v).Replace("\"", "\"\"").Replace("\r", " ").Replace("\n", " ") + "\"";
                _items.WriteLine($"{DateTime.Now:yyyy-MM-dd HH:mm:ss},{Context},{folder},{itemId},{result},{Q(detail.Length > 300 ? detail[..300] : detail)}");
            }
            catch { /* the item list must never stop a copy */ }
        }
    }

    public string SaveReport()
    {
        // release the files so they can be opened freely (a later line simply reopens its file)
        lock (_lock) { _items?.Dispose(); _items = null; _fullWriter?.Dispose(); _fullWriter = null; _errorWriter?.Dispose(); _errorWriter = null; }
        var path = Path.Combine(_root, "reports", $"copy-{_stamp}.md");
        lock (_lock) File.WriteAllText(path, _report.ToString());
        return path;
    }
}
