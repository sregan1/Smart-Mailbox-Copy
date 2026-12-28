namespace SmartMailboxCopy;

/// <summary>Something that happened to an already copied item in the source since it was copied. What: Changed, Updated, Moved, Deleted.</summary>
public sealed record SourceChange(string Folder, string ItemId, string What, string Detail);

/// <summary>One folder's items as the source lists them now (after any filters), with the folder's id and report position.</summary>
internal sealed record ListedFolder(string Id, string Path, IReadOnlyList<AdminItem> Items);

/// <summary>Everything listed from the source in this run, before any filter: which folders answered and where each item is.</summary>
internal sealed class SourcePresence
{
    public readonly HashSet<string> Folders = new(StringComparer.Ordinal);
    public readonly Dictionary<string, string> Items = new(StringComparer.Ordinal);   // item id -> folder id

    public void Add(string folderId, IEnumerable<AdminItem> items)
    {
        Folders.Add(folderId);
        foreach (var i in items) Items[i.Id] = folderId;
    }
}

/// <summary>The rules of a catch-up run: what changed, what moved, what is gone, and whether a target folder holds what it should.</summary>
internal static class CatchUp
{
    public static string Signature(AdminItem i) => i.Created == "" ? "" : $"{i.Type}|{i.Size}|{i.Created}";

    public static JournalEntry Copied(string folderId, AdminItem item, string targetId, string targetChangeKey) =>
        new(folderId, item.ChangeKey, targetId, targetChangeKey, Signature(item));

    public static bool Changed(JournalEntry e, AdminItem i) => e.ChangeKey != "" && i.ChangeKey != "" && e.ChangeKey != i.ChangeKey;

    /// <summary>
    /// Records from an older version hold only the item's id. Those still listed get their folder, change key and signature now, so that later
    /// runs can tell whether they changed, moved or were deleted.
    /// </summary>
    public static void Adopt(Journal journal, IReadOnlyList<ListedFolder> folders)
    {
        foreach (var f in folders)
            foreach (var i in f.Items)
                if (journal.Get(i.Id) is { Folder: "" } old) journal.MarkDone(i.Id, old with { Folder = f.Id, ChangeKey = i.ChangeKey, Signature = Signature(i) });
    }

    /// <summary>Copies whose source item is no longer in the folder it was copied from, by folder: their target ids (empty where unknown).</summary>
    public static ILookup<string, (string SourceId, string TargetId)> Kept(Journal journal, SourcePresence present) =>
        journal.Entries().Where(e => e.Value.MovedFrom == "" && e.Value.Folder != "" && present.Items.GetValueOrDefault(e.Key) != e.Value.Folder)
            .ToLookup(e => e.Value.Folder, e => (e.Key, e.Value.TargetId));

    /// <summary>
    /// An item that was moved in the source can come back under a new id and would be copied a second time. It is recognized when exactly one
    /// copied item that is no longer listed, and exactly one new item, share type, size and creation time. Returns what was found.
    /// </summary>
    public static List<SourceChange> RecognizeMoves(Journal journal, IReadOnlyList<ListedFolder> folders, SourcePresence present)
    {
        var entries = journal.Entries();
        var claimed = entries.Where(e => e.Value.MovedFrom != "").Select(e => e.Value.MovedFrom).ToHashSet();
        var gone = entries.Where(e => e.Value.Signature != "" && !claimed.Contains(e.Key) && !present.Items.ContainsKey(e.Key) && present.Folders.Contains(e.Value.Folder))
            .GroupBy(e => e.Value.Signature).Where(g => g.Count() == 1).ToDictionary(g => g.Key, g => g.First());
        var found = new List<SourceChange>();
        if (gone.Count == 0) return found;
        var fresh = folders.SelectMany(f => f.Items.Where(i => !journal.IsDone(i.Id)).Select(i => (Folder: f, Item: i)))
            .GroupBy(x => Signature(x.Item)).Where(g => g.Key != "" && g.Count() == 1);
        foreach (var g in fresh)
        {
            if (!gone.TryGetValue(g.Key, out var old)) continue;
            var (folder, item) = g.First();
            journal.MarkDone(item.Id, new JournalEntry(folder.Id, item.ChangeKey, Signature: g.Key, MovedFrom: old.Key));
            found.Add(new SourceChange(folder.Path, item.Id, "Moved", "moved in the source after it was copied; the copy stays where it is and no second one is made"));
        }
        return found;
    }

    /// <summary>Copied items that are no longer in the source (and were not recognized as moved). Reported only: nothing is deleted from the target.</summary>
    public static List<SourceChange> Deletions(Journal journal, IReadOnlyList<ListedFolder> folders, SourcePresence present)
    {
        var entries = journal.Entries();
        var moved = entries.Where(e => e.Value.MovedFrom != "").Select(e => e.Value.MovedFrom).ToHashSet();
        var paths = folders.ToDictionary(f => f.Id, f => f.Path);
        return entries.Where(e => e.Value.MovedFrom == "" && !moved.Contains(e.Key) && !present.Items.ContainsKey(e.Key) && paths.ContainsKey(e.Value.Folder) && present.Folders.Contains(e.Value.Folder))
            .Select(e => new SourceChange(paths[e.Value.Folder], e.Key, "Deleted", "no longer in the source folder it was copied from; its copy is kept in the target")).ToList();
    }

    /// <summary>
    /// Whether the ids the imports returned can be looked up in target folder listings. If not one of them is listed anywhere, they are not
    /// comparable and only counts are used, so that a difference in Microsoft's ids can never raise a false alarm.
    /// </summary>
    public static bool IdsComparable(Journal journal, IEnumerable<HashSet<string>> targetListings)
    {
        var known = journal.Entries().Select(e => e.Value.TargetId).Where(t => t != "").ToHashSet();
        return targetListings.Any(l => l.Overlaps(known));
    }

    /// <summary>Compares one target folder with what it should hold. Returns null when it is right, otherwise what is wrong.</summary>
    public static string? Reconcile(Journal journal, ListedFolder f, HashSet<string> target, ILookup<string, (string SourceId, string TargetId)> kept, bool merge, bool idsComparable)
    {
        var movedIn = f.Items.Count(i => journal.Get(i.Id) is { } e && (e.MovedFrom != "" || (e.Folder != "" && e.Folder != f.Id)));   // their copies are in another folder
        var keptHere = kept[f.Id].Count();   // copies whose source item has gone
        var expected = f.Items.Count - movedIn;
        var missing = !idsComparable ? 0 : f.Items.Count(i => journal.Get(i.Id) is { TargetId: not "" } e && (e.Folder == "" || e.Folder == f.Id) && !target.Contains(e.TargetId));
        // a container folder is this tool's alone, so extra items are wrong unless they are copies kept from an earlier run
        var countWrong = target.Count < expected || (!merge && target.Count > expected + keptHere);
        if (missing > 0) return $"copied items no longer in the target folder: {missing}";
        return countWrong ? $"source {f.Items.Count}, target {target.Count}" : null;
    }
}
