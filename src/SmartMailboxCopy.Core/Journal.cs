using System.Security.Cryptography;
using System.Text;

namespace SmartMailboxCopy;

/// <summary>
/// Remembers which source items were already imported so an interrupted copy can resume without duplicating mail.
/// One line per imported source item id, appended right after each successful import.
/// Known limit: if the process is killed between an import and its journal line, that one item is imported again on resume.
/// The file stays open while the copy runs (each line is flushed at once), so dispose the journal when the copy ends.
/// </summary>
internal sealed class Journal : IDisposable
{
    private readonly string _path;
    private readonly HashSet<string> _done = new(StringComparer.Ordinal);
    private readonly object _lock = new();
    private StreamWriter? _writer;
    private readonly FileStream _inUse;

    public Journal(string sourceUpn, string sourceFolder, string targetUpn, string targetFolder, bool fresh)
    {
        var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SmartMailboxCopy", "journals");
        Directory.CreateDirectory(dir);
        var key = Convert.ToHexString(SHA1.HashData(Encoding.UTF8.GetBytes($"{sourceUpn}|{sourceFolder}|{targetUpn}|{targetFolder}".ToLowerInvariant())));
        _path = Path.Combine(dir, key + ".jsonl");
        // one run at a time per source and target: a second one (the app and the command line, say) would copy the same items twice
        try { _inUse = new FileStream(_path + ".lock", FileMode.OpenOrCreate, FileAccess.Write, FileShare.None, 1, FileOptions.DeleteOnClose); }
        catch (IOException) { throw new RefusalException("Another copy of this source and target is running on this computer. Wait for it to finish."); }
        if (fresh && File.Exists(_path)) File.Delete(_path);
        if (File.Exists(_path))
        {
            using var rd = new StreamReader(new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite));
            string? line;
            while ((line = rd.ReadLine()) != null) if (line.Length > 0) _done.Add(line);
        }
    }

    public int Count { get { lock (_lock) return _done.Count; } }
    public bool IsDone(string sourceItemId) { lock (_lock) return _done.Contains(sourceItemId); }

    public void MarkDone(string sourceItemId)
    {
        lock (_lock)
        {
            if (!_done.Add(sourceItemId)) return;
            _writer ??= new StreamWriter(new FileStream(_path, FileMode.Append, FileAccess.Write, FileShare.ReadWrite), new UTF8Encoding(false)) { AutoFlush = true };
            _writer.WriteLine(sourceItemId);
        }
    }

    public void Dispose() { lock (_lock) { _writer?.Dispose(); _writer = null; _inUse.Dispose(); } }
}
