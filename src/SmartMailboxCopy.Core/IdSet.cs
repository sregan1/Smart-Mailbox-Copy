namespace SmartMailboxCopy;

/// <summary>Thread-safe set of ids, used by the request guards to recognize "our" folders and items.</summary>
internal sealed class IdSet
{
    private static readonly char[] UrlSeparators = { '/', '?', '&', '(', ')', '\'' };
    private readonly HashSet<string> _items = new(StringComparer.Ordinal);   // Graph ids are case-sensitive

    public void Add(string id) { lock (_items) _items.Add(id); }
    public bool Has(string id) { lock (_items) return _items.Contains(id); }

    /// <summary>
    /// True when the URL carries one of the ids. The fast path splits the URL into its path segments and looks each up in the set (constant time per
    /// segment, however many ids there are). Only when that finds nothing is every id tried as a plain substring, which keeps the exact old behavior
    /// for unusual URL shapes; that slow path only runs for a request that is about to be refused.
    /// </summary>
    public bool InUrl(string url)
    {
        lock (_items)
        {
            if (_items.Count == 0) return false;
            foreach (var part in url.Split(UrlSeparators, StringSplitOptions.RemoveEmptyEntries))
            {
                if (_items.Contains(part)) return true;
                if (part.Contains('%') && _items.Contains(Uri.UnescapeDataString(part))) return true;
            }
            return _items.Any(id => url.Contains(id));
        }
    }

    public int Count { get { lock (_items) return _items.Count; } }
}
