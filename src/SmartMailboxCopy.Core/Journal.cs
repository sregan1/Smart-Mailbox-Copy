using System.Security.Cryptography;
using System.Text;

namespace SmartMailboxCopy;

/// <summary>What is remembered about one copied source item. Ids, change keys and a size/date signature only; never content.</summary>
/// <param name="Folder">The source folder (import/export id) it was in when recorded; empty for a record made by an older version.</param>
/// <param name="TargetId">The id the import returned; empty when the tool did not create the target item itself (or an older version recorded it).</param>
/// <param name="Signature">Type, size and creation time: how an item that was moved (and so got a new id) is recognized.</param>
/// <param name="Verified">Compared with its source, field by field, and found identical.</param>
/// <param name="MovedFrom">The earlier source id, when this is an already copied item that turned up under a new one. No copy of its own was made.</param>
internal sealed record JournalEntry(string Folder = "", string ChangeKey = "", string TargetId = "", string TargetChangeKey = "", string Signature = "", bool Verified = false, string MovedFrom = "");

/// <summary>
/// Remembers which source items were already imported, and as what, so an interrupted copy can resume without duplicating mail and a later run
/// can tell what changed. One tab-separated line per item, appended right after each successful import; a later line for the same item replaces the
/// earlier one. Records from older versions (the source item id alone) are still read.
/// Known limit: if the process is killed between an import and its journal line, that one item is imported again on resume.
/// The file stays open while the copy runs (each line is flushed at once), so dispose the journal when the copy ends.
/// </summary>
internal sealed class Journal : IDisposable
{
    private const string ContainerKey = "#container";
    private readonly string _path;
    private readonly Dictionary<string, JournalEntry> _done = new(StringComparer.Ordinal);
    private readonly object _lock = new();
    private StreamWriter? _writer;
    private readonly FileStream _inUse;

    public Journal(string sourceUpn, string sourceFolder, string targetUpn, string targetFolder, bool fresh)
    {
        var dir = Path.Combine(AppData.Root, "journals");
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
            while ((line = rd.ReadLine()) != null)
            {
                if (line.Length == 0) continue;
                var p = line.Split('\t');
                if (p[0] == ContainerKey) { Container = p.Length > 1 ? p[1] : ""; continue; }
                string F(int i) => i < p.Length ? p[i] : "";
                _done[p[0]] = new JournalEntry(F(1), F(2), F(3), F(4), F(5), F(6) == "1", F(7));
            }
        }
    }

    public int Count { get { lock (_lock) return _done.Count; } }
    public bool IsDone(string sourceItemId) { lock (_lock) return _done.ContainsKey(sourceItemId); }
    public JournalEntry? Get(string sourceItemId) { lock (_lock) return _done.GetValueOrDefault(sourceItemId); }
    public List<KeyValuePair<string, JournalEntry>> Entries() { lock (_lock) return _done.ToList(); }

    /// <summary>The id of the target folder this tool created for the copy; empty when it did not create one. Lets a run that copied nothing be run again.</summary>
    public string Container { get; private set; } = "";
    public void MarkContainer(string targetFolderId)
    {
        lock (_lock) { Container = targetFolderId; Writer().WriteLine($"{ContainerKey}\t{targetFolderId}"); }
    }

    private StreamWriter Writer() => _writer ??= new StreamWriter(new FileStream(_path, FileMode.Append, FileAccess.Write, FileShare.ReadWrite), new UTF8Encoding(false)) { AutoFlush = true };

    /// <summary>Records an item, replacing any earlier record of it.</summary>
    public void MarkDone(string sourceItemId, JournalEntry? entry = null)
    {
        entry ??= new JournalEntry();
        lock (_lock)
        {
            if (_done.TryGetValue(sourceItemId, out var had) && had == entry) return;
            _done[sourceItemId] = entry;
            Writer().WriteLine(string.Join('\t', sourceItemId, entry.Folder, entry.ChangeKey, entry.TargetId, entry.TargetChangeKey, entry.Signature, entry.Verified ? "1" : "0", entry.MovedFrom));
        }
    }

    public void MarkVerified(string sourceItemId)
    {
        lock (_lock) if (_done.TryGetValue(sourceItemId, out var e) && !e.Verified) MarkDone(sourceItemId, e with { Verified = true });
    }

    public void Dispose() { lock (_lock) { _writer?.Dispose(); _writer = null; _inUse.Dispose(); } }
}
