namespace SmartMailboxCopy;

/// <summary>What the source side is allowed to touch: only the one designated folder and the items listed from it.</summary>
internal sealed class SourceScope
{
    public string MailFolderId = "";
    public string AdminFolderId = "";
    public readonly IdSet MessageIds = new();     // mail-API message ids listed from the designated folder
    public readonly IdSet AdminItemIds = new();   // import/export-API item ids listed from the designated folder
    public readonly IdSet TreeFolders = new();    // tree mode: import/export-API folder ids discovered by walking the source tree
    public readonly IdSet MailFolders = new();    // tree mode: mail-API folder ids resolved for the verification pass (read-only)
}

/// <summary>What the target side is allowed to touch: only the destination folder this run created or resumed.</summary>
internal sealed class TargetScope
{
    public readonly IdSet Folders = new();
    public readonly IdSet Messages = new();
    public readonly IdSet AdminFolders = new();   // tree mode: import/export-API ids of folders this run created or resumed
    public bool TypedFolders;                     // set only when tasks, notes and journal are being copied
}

/// <summary>
/// The safety rules, enforced on every request:
///  - the SOURCE is read-only (GETs inside the designated folder, plus exportItems, which only reads);
///  - the TARGET may only create the destination folder, create an import session, and read what it created.
/// </summary>
internal static class Guards
{
    private const string G = GraphHttp.Graph;

    /// <summary>Well-known folders that merge mode maps onto the target's real folders (read to find their ids; items are only ever added).</summary>
    public static readonly string[] MergeableWellKnown = { "inbox", "sentitems", "drafts", "deleteditems", "junkemail", "archive" };   // not outbox: unsent mail is never copied (see TreeCopier)

    /// <summary>Tree mode: the source may read the folder tree and items of folders discovered from it; the target may only create folders under the container this run owns.</summary>
    public static void ApplyTree(TenantSession src, SourceScope ss, TenantSession tgt, TargetScope ts)
    {
        src.Allowed = (method, url) =>
        {
            if (method == HttpMethod.Get)
            {
                if (url.StartsWith($"{G}{src.Me}?$select=")) return true;
                if (url.Contains(src.Me + "/settings/exchange")) return true;
                if (src.MailboxId != "" && url.Contains("/admin/exchange/mailboxes/" + src.MailboxId + "/folders", StringComparison.OrdinalIgnoreCase))
                    return !url.Contains("/items", StringComparison.OrdinalIgnoreCase) || ss.TreeFolders.InUrl(url);
                // verification pass: read-only mail-API reads of folders resolved from the tree, and of messages listed from them
                if (url.StartsWith($"{G}{src.Me}/mailFolders?")) return true;
                return ss.MailFolders.InUrl(url) || ss.MessageIds.InUrl(url);
            }
            return method == HttpMethod.Post && src.MailboxId != "" && url == $"{G}/admin/exchange/mailboxes/{src.MailboxId}/exportItems";
        };

        tgt.Allowed = (method, url) =>
        {
            if (method == HttpMethod.Get && (url.StartsWith($"{G}{tgt.Me}?$select=") || url.Contains(tgt.Me + "/settings/exchange"))) return true;
            if (method == HttpMethod.Get && url.StartsWith($"{G}{tgt.Me}/mailFolders?")) return true;              // find the container by name
            if (method == HttpMethod.Get && (url.StartsWith($"{G}{tgt.Me}/mailFolders/msgfolderroot?") || MergeableWellKnown.Any(n => url.StartsWith($"{G}{tgt.Me}/mailFolders/{n}?")))) return true;   // merge mode: locate real folders
            if (method == HttpMethod.Post && url == $"{G}{tgt.Me}/mailFolders") return true;                       // create the container
            // additional calendars and contact folders (copied with --include-pim): look up by name, create under the default ones, or under our own contact folders
            if (method == HttpMethod.Get && (url.StartsWith($"{G}{tgt.Me}/calendars?") || url.StartsWith($"{G}{tgt.Me}/contactFolders?"))) return true;
            if (method == HttpMethod.Post && (url == $"{G}{tgt.Me}/calendars" || url == $"{G}{tgt.Me}/contactFolders")) return true;
            if (method == HttpMethod.Post && url.EndsWith("/childFolders") && ts.Folders.InUrl(url)) return true;  // create folders only under our own
            if (tgt.MailboxId != "" && url.Contains("/admin/exchange/mailboxes/" + tgt.MailboxId, StringComparison.OrdinalIgnoreCase))
            {
                if (method == HttpMethod.Get && url.Contains("/folders", StringComparison.OrdinalIgnoreCase) && (!url.Contains("/items", StringComparison.OrdinalIgnoreCase) || ts.AdminFolders.InUrl(url))) return true;
                if (method == HttpMethod.Post && url.EndsWith("/createImportSession", StringComparison.OrdinalIgnoreCase)) return true;
                // tasks, notes and journal folders are typed folders: created at the top, or under one this run owns
                if (ts.TypedFolders && method == HttpMethod.Post && url == $"{G}/admin/exchange/mailboxes/{tgt.MailboxId}/folders") return true;
                if (ts.TypedFolders && method == HttpMethod.Post && url.EndsWith("/childFolders") && ts.AdminFolders.InUrl(url)) return true;
            }
            return method == HttpMethod.Get && (ts.Folders.InUrl(url) || ts.Messages.InUrl(url));   // read-back for verification
        };
    }

    /// <summary>Archive mailboxes: the source may list folders and items and export; the target may list, create folders and import. Nothing else.</summary>
    public static void ApplyArchive(TenantSession src, SourceScope ss, TenantSession tgt, TargetScope ts)
    {
        var sBase = $"{src.ApiRoot}/admin/exchange/mailboxes/{src.MailboxId}/";
        var tBase = $"{tgt.ApiRoot}/admin/exchange/mailboxes/{tgt.MailboxId}/";
        src.Allowed = (method, url) =>
        {
            if (!url.StartsWith(sBase.TrimEnd('/'), StringComparison.OrdinalIgnoreCase)) return false;
            if (method == HttpMethod.Get)
                return url.Contains("/folders", StringComparison.OrdinalIgnoreCase) && (!url.Contains("/items", StringComparison.OrdinalIgnoreCase) || ss.TreeFolders.InUrl(url));
            return method == HttpMethod.Post && url == sBase + "exportItems";
        };
        tgt.Allowed = (method, url) =>
        {
            if (!url.StartsWith(tBase.TrimEnd('/'), StringComparison.OrdinalIgnoreCase)) return false;
            if (method == HttpMethod.Get)
                return url.Contains("/folders", StringComparison.OrdinalIgnoreCase) && (!url.Contains("/items", StringComparison.OrdinalIgnoreCase) || ts.AdminFolders.InUrl(url));
            if (method != HttpMethod.Post) return false;
            return url == tBase + "createImportSession" || url == tBase + "folders" || (url.EndsWith("/childFolders") && ts.AdminFolders.InUrl(url));
        };
    }

    /// <summary>Categories and mailbox settings: the source is read only; the target may add categories and sender choices and update mailboxSettings.
    /// That update is the only change to anything existing the tool ever makes, and only to those settings.</summary>
    public static void ApplySettings(TenantSession src, TenantSession tgt)
    {
        static bool Read(TenantSession s, HttpMethod m, string url) => m == HttpMethod.Get &&
            (url == $"{G}{s.Me}/mailboxSettings" || url.StartsWith($"{G}{s.Me}/outlook/masterCategories") || url.StartsWith($"{G}{s.Me}/inferenceClassification/overrides"));
        src.Allowed = (method, url) => Read(src, method, url);
        tgt.Allowed = (method, url) => Read(tgt, method, url)
            || (method == HttpMethod.Post && (url == $"{G}{tgt.Me}/outlook/masterCategories" || url == $"{G}{tgt.Me}/inferenceClassification/overrides"))
            || (method == HttpMethod.Patch && url == $"{G}{tgt.Me}/mailboxSettings");
    }

    /// <summary>Mail rules: the source is read only; the target may look up folders by name and add Inbox rules. No update, no delete.</summary>
    public static void ApplyRules(TenantSession src, TenantSession tgt)
    {
        src.Allowed = (method, url) => method == HttpMethod.Get && url.StartsWith($"{G}{src.Me}/mailFolders/");
        tgt.Allowed = (method, url) =>
            (method == HttpMethod.Get && url.StartsWith($"{G}{tgt.Me}/mailFolders")) ||
            (method == HttpMethod.Post && url == $"{G}{tgt.Me}/mailFolders/inbox/messageRules");
    }

    public static void Apply(TenantSession src, SourceScope ss, TenantSession tgt, TargetScope ts)
    {
        src.Allowed = (method, url) =>
        {
            if (method == HttpMethod.Get)
            {
                if (url.StartsWith($"{G}{src.Me}?$select=")) return true;                                        // identity check
                if (url.Contains(src.Me + "/settings/exchange")) return true;                                    // mailbox id
                if (url.StartsWith($"{G}{src.Me}/mailFolders?")) return true;                                    // top-level folder lookup by name
                if (ss.MailFolderId != "" && url.Contains(src.Me + "/mailFolders/" + ss.MailFolderId)) return true;
                if (ss.MessageIds.InUrl(url)) return true;
                if (src.MailboxId != "" && url.Contains("/admin/exchange/mailboxes/" + src.MailboxId + "/folders", StringComparison.OrdinalIgnoreCase))
                    return !url.Contains("/items") || (ss.AdminFolderId != "" && url.Contains(ss.AdminFolderId));
                return false;
            }
            // exportItems reads only; the caller checks that every id came from the designated folder
            return method == HttpMethod.Post && src.MailboxId != "" && url == $"{G}/admin/exchange/mailboxes/{src.MailboxId}/exportItems";
        };

        tgt.Allowed = (method, url) =>
        {
            if (method == HttpMethod.Get && (url.StartsWith($"{G}{tgt.Me}?$select=") || url.Contains(tgt.Me + "/settings/exchange"))) return true;
            if (method == HttpMethod.Get && url.StartsWith($"{G}{tgt.Me}/mailFolders?")) return true;              // find the destination folder by name
            if (method == HttpMethod.Post && url == $"{G}{tgt.Me}/mailFolders") return true;                       // create the destination folder
            if (tgt.MailboxId != "" && url.Contains("/admin/exchange/mailboxes/" + tgt.MailboxId, StringComparison.OrdinalIgnoreCase))
            {
                if (method == HttpMethod.Get && url.Contains("/folders", StringComparison.OrdinalIgnoreCase) && !url.Contains("/items", StringComparison.OrdinalIgnoreCase)) return true;
                if (method == HttpMethod.Post && url.EndsWith("/createImportSession", StringComparison.OrdinalIgnoreCase)) return true;
            }
            // read-back of what this run created, for verification; never a write or a delete
            return method == HttpMethod.Get && (ts.Folders.InUrl(url) || ts.Messages.InUrl(url));
        };
    }
}
