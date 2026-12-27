using System.Text.Json;

namespace SmartMailboxCopy;

public sealed class TreeOptions
{
    /// <summary>Container mode: the new top-level target folder everything is copied into. Leave empty when MergeWellKnown is set.</summary>
    public string TargetContainer { get; init; } = "";
    /// <summary>
    /// Merge mode (M2): Inbox, Sent Items, Drafts, Deleted Items, Junk and Archive go into the target's real folders, and the rest of the tree
    /// is recreated under the matching parent (top-level user folders at the target's root). Items are only ever added; nothing is deleted.
    /// </summary>
    public bool MergeWellKnown { get; init; }
    /// <summary>Merge mode refuses to import into a target folder that already holds mail on a fresh run, unless this is set.</summary>
    public bool AllowNonEmpty { get; init; }
    /// <summary>Skip source items whose internet message id is already in the target folder (so a re-run, or a lost journal, cannot duplicate mail). On by default.</summary>
    public bool Dedupe { get; init; } = true;
    /// <summary>
    /// M3, first step (merge mode only): also copy the default Contacts and Calendar folders into the target's default ones, through the same
    /// import/export path. Counted and reconciled, not yet compared field by field. Other contact/calendar folders are still skipped.
    /// </summary>
    public bool IncludePim { get; init; }
    /// <summary>Merge mode only: also copy tasks, notes and journal folders. A folder of the same name is reused, otherwise one is created with the same type.</summary>
    public bool IncludeOther { get; init; }
    /// <summary>Also copy the in-place archive mailbox into the target's archive (preview API). See ArchiveCopier.</summary>
    public bool IncludeArchive { get; init; }
    /// <summary>Also copy Inbox rules. They are always created switched off, for someone to review.</summary>
    public bool IncludeRules { get; init; }
    /// <summary>With IncludePim: copy only the default Contacts and Calendar and skip every mail folder (a safe way to test calendar copying on its own).</summary>
    public bool PimOnly { get; init; }
    /// <summary>With IncludePim: also copy the person's additional calendars and contact folders (recreated in the target by name; an existing one of the same name is reused). Tasks, notes and journal are covered by IncludeOther.</summary>
    public bool ExtraPim { get; init; } = true;
    /// <summary>Names of additional calendars or contact folders to leave out (for example a subscribed holiday calendar). Matched without regard to case; a contact folder takes its subfolders with it.</summary>
    public HashSet<string> LeaveOutPimNames { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Top-level well-known folders (inbox, sentitems, drafts, deleteditems, junkemail, archive, outbox) left out together with everything under them.</summary>
    public HashSet<string> ExcludeWellKnown { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Leave out the top-level folders the person created themselves (and everything under them).</summary>
    public bool ExcludeUserFolders { get; init; }
    /// <summary>Leave out specific top-level folders by their exact name, with everything under them. Matched without regard to case. The folder names are never logged.</summary>
    public HashSet<string> ExcludeFolderNames { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Only mail created in the source mailbox on or after this moment (UTC). Normally that is when it arrived. Does not apply to contacts and calendar.</summary>
    public DateTime? CreatedOnOrAfter { get; init; }
    /// <summary>Skip mail items larger than this many bytes; 0 means no limit. Does not apply to contacts and calendar.</summary>
    public long MaxItemBytes { get; init; }
    /// <summary>Safety limit on the total number of items in the whole tree.</summary>
    public int MaxItems { get; init; } = 500;
    public bool Fresh { get; init; }
    public bool AllowExisting { get; init; }
    public bool AppOnly { get; init; }
    /// <summary>Selectable, off by default. Room and equipment mailboxes are not supported yet; setting this stops the run.</summary>
    public bool IncludeRooms { get; init; }
    /// <summary>Read-only survey: sign in to the SOURCE only, list the folder tree and item counts, change nothing, never touch the target.</summary>
    public bool ScanOnly { get; init; }
    /// <summary>Compare every copied message with its source, field by field, after the counts are reconciled.</summary>
    public bool Verify { get; init; } = true;
}

/// <summary>One folder's result, for the results report. Kind is the well-known name, or empty for a folder the person created.</summary>
public sealed record FolderResult(string Path, string Name, string Kind, int Items, int Copied, int AlreadyDone, int Failed, int? TargetCount, string Status);
/// <summary>Something that needs a look: a failed item (opaque id, never content), a folder whose counts differ, a folder that could not be compared.</summary>
public sealed record ItemIssue(string Folder, string ItemId, string What, string Detail);

public sealed record TreeOutcome(int Folders, int SkippedFolders, int Listed, int AlreadyDone, int Imported, int Failed, int CountMismatches, VerifyOutcome? Verification = null, long Bytes = 0,
    IReadOnlyList<FolderResult>? FolderResults = null, IReadOnlyList<ItemIssue>? Issues = null, IReadOnlyList<string>? Skipped = null, bool Stopped = false);

/// <summary>A folder found in the source tree. Path is its position (for example 3.2), not its name. Name is for the screen only; the engine never logs it.</summary>
public sealed record FolderInfo(string Path, string WellKnown, int Depth, int ItemCount, string Name = "");
/// <summary>Where one folder stands. Status: Waiting, Copying, Done, Failed items, Mismatch.</summary>
public sealed record FolderProgress(string Path, int Imported, int AlreadyDone, int Failed, string Status);
public sealed record TreeTotals(int Total, int Imported, int AlreadyDone, int Failed, int Mismatches);

/// <summary>
/// Copies a source mailbox's whole mail folder tree into a new container folder in the target mailbox (same or different tenant),
/// using the import/export API. The source is only read. Nothing is merged into existing target folders.
/// Folder names are never written to logs: folders are identified by their position in the tree (for example 3.2) and, for system folders, their well-known name.
/// </summary>
public sealed class TreeCopier
{
    private const string G = GraphHttp.Graph;
    private static readonly HashSet<string> SkipWellKnown = new(StringComparer.OrdinalIgnoreCase)
    { "conflicts", "syncissues", "localfailures", "serverfailures", "searchfolders", "recoverableitemsroot", "recoverableitemsdeletions", "recoverableitemsversions", "recoverableitemspurges", "scheduled",
      "outbox" };   // unsent mail: landing in a live Outbox could be sent by Outlook, so it is never copied
    private static readonly string[] NonMailTypeHints = { "contact", "appointment", "calendar", "task", "stickynote", "journal" };

    /// <summary>Imports running at once into one target mailbox: about 4 is the measured sweet spot before throttling.</summary>
    private const int ImportParallelism = 4;
    /// <summary>An export batch holds at most 20 items and about this many bytes (each arrives as one base64 string, so memory use is a few times this; the export runs ahead of the imports, so two batches can be in memory at once).</summary>
    internal const long MaxBatchBytes = 25L * 1024 * 1024;

    /// <summary>Splits items into batches of at most maxCount items and maxBytes bytes. An item bigger than maxBytes travels alone.</summary>
    internal static IEnumerable<List<AdminItem>> BatchBySize(List<AdminItem> items, int maxCount, long maxBytes)
    {
        var cur = new List<AdminItem>(); long bytes = 0;
        foreach (var i in items)
        {
            if (cur.Count > 0 && (cur.Count >= maxCount || bytes + i.Size > maxBytes)) { yield return cur; cur = new List<AdminItem>(); bytes = 0; }
            cur.Add(i); bytes += i.Size;
        }
        if (cur.Count > 0) yield return cur;
    }

    private readonly CopyConfig _cfg; private readonly TreeOptions _opt; private readonly RunLog _log;
    public TreeCopier(CopyConfig cfg, TreeOptions opt, RunLog log) { _cfg = cfg; _opt = opt; _log = log; }

    // Offline tests only: an in-memory Graph and a token that needs no sign-in.
    internal HttpMessageHandler? Handler { get; init; }
    internal Func<Task<string>>? TokenOverride { get; init; }

    // Progress for a UI. Raised from the copy's thread; a subscriber must not throw or block.
    public event Action<string>? PhaseChanged;
    /// <summary>The phase number (1 to 6) that has just started; for a progress display.</summary>
    public event Action<int>? PhaseStep;
    /// <summary>Messages compared so far and in total during the field-by-field comparison.</summary>
    public event Action<int, int>? VerifyProgress;
    private GraphHttp? _httpInUse;
    /// <summary>How many requests per mailbox are allowed at once right now (4 normally, fewer while Microsoft is throttling).</summary>
    public int CurrentLimit => _httpInUse?.CurrentLimit ?? 4;
    public event Action<IReadOnlyList<FolderInfo>>? FoldersDiscovered;
    public event Action<FolderProgress>? FolderChanged;
    public event Action<TreeTotals>? TotalsChanged;
    private void Raise(Action a) { try { a(); } catch { /* a UI problem must never stop a copy */ } }

    private sealed record SrcFolder(string Id, string ParentId, string Name, string WellKnown, string Path, int ItemCount, List<AdminItem> Items, string Type = "");

    public async Task<TreeOutcome> RunAsync(CancellationToken ct = default)
    {
        if (_opt.IncludeRooms)
            throw new NotSupportedException("--include-rooms: room, equipment and shared mailboxes are not supported yet (needs app-only mode and calendar support). See the user guide, section 12.");
        if (_opt.MergeWellKnown == (_opt.TargetContainer != ""))
            throw new InvalidOperationException("Choose exactly one: a target container folder, or merge mode into the target's real folders.");
        if (_opt.PimOnly && !(_opt.IncludePim && _opt.MergeWellKnown))
            throw new InvalidOperationException("--pim-only needs --merge-wellknown and --include-pim.");
        if (_opt.IncludePim && !_opt.MergeWellKnown)
            throw new InvalidOperationException("--include-pim needs --merge-wellknown: contacts and calendar cannot be copied into a container folder; they go into the target's default Contacts and Calendar.");
        if (_opt.IncludeOther && !_opt.MergeWellKnown)
            throw new InvalidOperationException("--include-other needs --merge-wellknown: tasks, notes and journal go into the target's own folders.");
        if (!_opt.ScanOnly && _cfg.IsProtected(_cfg.Target.Upn))
            throw new RefusalException(ProtectedCheck.Message);
        _log.Hide(_cfg.Source.Upn, _cfg.Target.Upn, _cfg.Source.ClientSecret, _cfg.Target.ClientSecret);
        var started = DateTime.Now;
        var http = new GraphHttp(_log, Handler) { Cancel = ct };   // Stop reaches every phase, including verification and the waits between retries
        _httpInUse = http;
        var issues = new List<ItemIssue>();
        void Issue(string folder, string id, string what, string detail) { lock (issues) if (issues.Count < 10000) issues.Add(new ItemIssue(folder, id, what, detail)); }
        var src = new TenantSession(SessionRole.Source, _cfg.Source, _opt.AppOnly, _log, _cfg.MayRememberSignIn(SessionRole.Source, _cfg.Source),
            _opt.IncludeRules ? new[] { "MailboxSettings.Read" } : null) { TokenOverride = TokenOverride };
        var tgt = new TenantSession(SessionRole.Target, _cfg.Target, _opt.AppOnly, _log, _cfg.MayRememberSignIn(SessionRole.Target, _cfg.Target),
            (_opt.IncludeRules ? new[] { "MailboxSettings.ReadWrite" } : Array.Empty<string>())
                .Concat(_opt.IncludeOther || _opt.IncludeArchive ? new[] { "MailboxFolder.ReadWrite" } : Array.Empty<string>())) { TokenOverride = TokenOverride };
        var ss = new SourceScope(); var ts = new TargetScope { TypedFolders = _opt.IncludeOther };
        Guards.ApplyTree(src, ss, tgt, ts);
        var resolver = new MailResolver(http, src, ss);

        Phase(1, "Sign in and verify the accounts", started);
        await VerifyIdentityAsync(http, src);
        if (!_opt.ScanOnly) ProtectedCheck.Refuse(_cfg, await VerifyIdentityAsync(http, tgt));

        // ---- source: read-only discovery of the tree and its items ----
        Phase(2, "Source (read-only): walk the folder tree and list items", started);
        src.MailboxId = await ImportExportApi.GetMailboxIdAsync(http, src);
        var skipped = new List<string>();
        var unlisted = new HashSet<string>();
        var folders = await EnumerateAsync(http, src, ss, skipped, unlisted);
        if (_opt.PimOnly)
        {
            var mailFolders = folders.Count;
            var pimRoots = folders.Where(f => f.ParentId == "" && (string.Equals(f.WellKnown, "contacts", StringComparison.OrdinalIgnoreCase) || string.Equals(f.WellKnown, "calendar", StringComparison.OrdinalIgnoreCase))).Select(f => f.Path).ToList();
            folders = folders.Where(f => pimRoots.Any(r => f.Path == r || f.Path.StartsWith(r + ".")) || (_opt.ExtraPim && PimKind(f.Type) != "")).ToList();
            _log.Info($"Calendar and contacts only: {folders.Count} of {mailFolders} folders kept; every mail folder is left out.");
        }
        var total = folders.Sum(f => f.ItemCount);
        _log.Info($"{folders.Count} folders to copy, {skipped.Count} skipped, {total} items in total (limit {_opt.MaxItems}).");
        foreach (var s in skipped) _log.Warn($"skipped folder {s}");
        _log.Info("Item types: " + string.Join(", ", folders.SelectMany(f => f.Items).GroupBy(i => i.Type).Select(g => $"{g.Key} x{g.Count()}")));
        if (!_opt.ScanOnly && total > _opt.MaxItems) throw new InvalidOperationException($"The tree has {total} items, more than the limit of {_opt.MaxItems}. Raise the limit (command line: --max) if that is intended.");
        foreach (var i in folders.SelectMany(f => f.Items)) ss.AdminItemIds.Add(i.Id);
        Raise(() => FoldersDiscovered?.Invoke(folders.Select(f => new FolderInfo(f.Path, f.WellKnown, f.Path.Count(ch => ch == '.'), f.ItemCount, f.Name)).ToList()));
        Raise(() => TotalsChanged?.Invoke(new TreeTotals(total, 0, 0, 0, 0)));
        if (_opt.ScanOnly)
        {
            var mb = folders.Sum(f => f.Items.Sum(i => i.Size)) / 1048576.0;
            if (_opt.IncludeArchive) await new ArchiveCopier(http, src, tgt, _cfg, _opt, _log, Issue).ScanAsync(ct);
            if (_opt.IncludeRules) await new RulesCopier(http, src, tgt, _log, Issue).ScanAsync();
            _log.Info($"\nScan complete in {(DateTime.Now - started).TotalMinutes:0.0} min: {folders.Count} folders, {total} items, about {mb:0.0} MB. Nothing was changed and the target was not contacted.");
            return new TreeOutcome(folders.Count, skipped.Count, total, 0, 0, 0, 0, null, folders.Sum(f => f.Items.Sum(i => i.Size)));
        }

        using var journal = new Journal(_cfg.Source.Upn, "*tree*", _cfg.Target.Upn, _opt.MergeWellKnown ? "*merge*" : _opt.TargetContainer, _opt.Fresh);
        if (journal.Count > 0) _log.Info($"Resuming: {journal.Count} items were already imported by an earlier run.");
        var freshRun = journal.Count == 0;     // the journal fills up during the run, so remember how it started

        // ---- target: the container folder (container mode) or the real well-known folders (merge mode) ----
        string rootMailId; string? rootAdminId;                                    // where top-level source folders go
        var wkTargets = new Dictionary<string, (string MailId, string AdminId)>(StringComparer.OrdinalIgnoreCase);   // well-known name -> real target folder
        var skippedIds = new HashSet<string>();                                    // merge mode: source folders left out (empty system folders)
        if (_opt.MergeWellKnown)
        {
            Phase(3, "Target: locate the real well-known folders (merge mode)", started);
            tgt.MailboxId = await ImportExportApi.GetMailboxIdAsync(http, tgt);
            rootMailId = (await GetWellKnownAsync(http, tgt, "msgfolderroot") ?? throw new InvalidOperationException("Could not locate the top of the target mailbox.")).Id; rootAdminId = null;
            ts.Folders.Add(rootMailId);
            var tooFull = new List<string>();
            foreach (var f in folders.Where(x => x.ParentId == "" && x.WellKnown != ""))
            {
                var hasDescendants = folders.Any(x => x.Path.StartsWith(f.Path + "."));
                if (_opt.IncludeOther && OtherKind(f.Type) != "") continue;   // tasks, notes, journal: located or created in the copy phase
                if (_opt.IncludePim && (string.Equals(f.WellKnown, "contacts", StringComparison.OrdinalIgnoreCase) || string.Equals(f.WellKnown, "calendar", StringComparison.OrdinalIgnoreCase)))
                {
                    // contacts and calendar are not mail folders: only the import/export-API id exists (no mail-API id, no dedupe by message id)
                    var pimAdmin = await FindAdminWellKnownAsync(http, tgt, f.WellKnown);
                    ts.AdminFolders.Add(pimAdmin);
                    wkTargets[f.WellKnown] = ("", pimAdmin);
                    var pimExisting = (await ImportExportApi.ListItemsAsync(http, tgt, pimAdmin)).Count;
                    _log.Info($"folder {f.Path} [{f.WellKnown}] merges into the target's default {f.WellKnown} folder, which holds {pimExisting} items now.");
                    if (freshRun && f.ItemCount > 0 && pimExisting > 0) tooFull.Add($"{f.WellKnown} ({pimExisting} items)");
                    continue;
                }
                if (!Guards.MergeableWellKnown.Contains(f.WellKnown, StringComparer.OrdinalIgnoreCase))
                {
                    // not mapped (conversation history, yammer...): skipped when nothing in its subtree has items, otherwise copied as an ordinary folder
                    var subtree = folders.Where(x => x.Path == f.Path || x.Path.StartsWith(f.Path + ".")).Sum(x => x.ItemCount);
                    if (subtree == 0) { skippedIds.Add(f.Id); _log.Info($"folder {f.Path} [{f.WellKnown}]: system folder with no items, left out."); }
                    else _log.Warn($"folder {f.Path} [{f.WellKnown}]: no matching real folder in the target; it is copied as an ordinary folder.");
                    continue;
                }
                if (f.ItemCount == 0 && !hasDescendants) { skippedIds.Add(f.Id); _log.Info($"folder {f.Path} [{f.WellKnown}]: empty, left out."); continue; }
                if (await GetWellKnownAsync(http, tgt, f.WellKnown.ToLowerInvariant()) is not var (mid, existing))
                {
                    _log.Warn($"folder {f.Path} [{f.WellKnown}]: the target has no {f.WellKnown} folder of its own; it is copied as an ordinary folder.");
                    continue;
                }
                ts.Folders.Add(mid);
                var aid = await FindAdminWellKnownAsync(http, tgt, f.WellKnown);
                ts.AdminFolders.Add(aid);
                wkTargets[f.WellKnown] = (mid, aid);
                _log.Info($"folder {f.Path} [{f.WellKnown}] merges into the target's real {f.WellKnown} folder, which holds {existing} items now.");
                if (freshRun && f.ItemCount > 0 && existing > 0) tooFull.Add($"{f.WellKnown} ({existing} items)");
            }
            if (tooFull.Count > 0 && !_opt.AllowNonEmpty)
                throw new RefusalException($"These target folders already hold mail: {string.Join(", ", tooFull)}. Nothing was written. To add the source's mail alongside it, tick \"add alongside mail that is already there\" on the Options step (command line: --allow-nonempty). Existing mail is never changed or deleted. This also applies after \"Start over\", because the earlier copy's mail is now in those folders.");
        }
        else
        {
            Phase(3, "Target: find or create the container folder", started);
            tgt.MailboxId = await ImportExportApi.GetMailboxIdAsync(http, tgt);
            var top = await http.GetAllAsync(tgt, $"{G}{tgt.Me}/mailFolders?$filter=displayName eq '{Uri.EscapeDataString(_opt.TargetContainer.Replace("'", "''"))}'&$select=id,displayName");
            if (top.Count > 1) throw new InvalidOperationException($"The target mailbox has {top.Count} top-level folders named '{_opt.TargetContainer}'. Pick a different name.");
            if (top.Count == 1)
            {
                if (journal.Count == 0 && !_opt.AllowExisting)
                    throw new InvalidOperationException($"The container folder '{_opt.TargetContainer}' already exists and no earlier run is recorded. Choose another folder name on the Options step (command line: --allow-existing to use it anyway).");
                rootMailId = top[0].GetProperty("id").GetString()!;
                _log.Info("Using the existing container folder.");
            }
            else
            {
                if (journal.Count > 0) throw new InvalidOperationException("An earlier run is recorded but its container folder is gone. Tick \"Start over\" under Advanced on the Options step (command line: --fresh).");
                var (cs, cj, cb) = await http.JsonAsync(tgt, HttpMethod.Post, $"{G}{tgt.Me}/mailFolders", new { displayName = _opt.TargetContainer });
                if (cs == 409)   // a retried create after the first one went through: use the folder that is there now
                {
                    var again = await http.GetAllAsync(tgt, $"{G}{tgt.Me}/mailFolders?$filter=displayName eq '{Uri.EscapeDataString(_opt.TargetContainer.Replace("'", "''"))}'&$select=id,displayName");
                    if (again.Count != 1) throw new InvalidOperationException($"Could not create the container folder ({cs}): {GraphHttp.Truncate(cb)}");
                    rootMailId = Str(again[0], "id");
                    _log.Info("The container folder already exists (created a moment ago); using it.");
                }
                else
                {
                    if (cs != 201) throw new InvalidOperationException($"Could not create the container folder ({cs}): {GraphHttp.Truncate(cb)}");
                    rootMailId = cj.GetProperty("id").GetString()!;
                    _log.Info("Created the container folder.");
                }
            }
            ts.Folders.Add(rootMailId);
            rootAdminId = await FindAdminFolderAsync(http, tgt, null, _opt.TargetContainer);
            ts.AdminFolders.Add(rootAdminId);
        }

        // ---- recreate the tree (parents come before children) and copy ----
        Phase(4, "Recreate the tree and copy items (export from source, import into target)", started);
        var map = new Dictionary<string, (string MailId, string AdminId)>();      // source folder id -> target ids
        var mailKids = new Dictionary<string, Dictionary<string, string>>();       // target parent mail id -> name -> mail id
        var pimCreated = new Dictionary<string, string>();                         // source id of an additional calendar / contact folder -> the id Graph gave the target one
        ImportSession? session = null;
        var sessionLock = new SemaphoreSlim(1, 1);
        // One import session shared by the parallel imports. A new one is made when it is nearly expired, or when the caller's was refused (401/403).
        async Task<ImportSession> SessionAsync(ImportSession? refused)
        {
            await sessionLock.WaitAsync(ct);
            try
            {
                if (session == null || session.NearlyExpired || (refused != null && ReferenceEquals(session, refused))) session = await ImportExportApi.CreateSessionAsync(http, tgt);
                return session;
            }
            finally { sessionLock.Release(); }
        }
        var folderStats = new Dictionary<string, (int Copied, int AlreadyDone, int Failed, string Status)>();   // source folder id -> what happened
        var targetCounts = new Dictionary<string, int>();                                                       // source folder id -> items in the target folder afterwards
        int imported = 0, failed = 0, already = 0, mismatches = 0;
        var reportLock = new object();
        var stopped = false;   // Stop was pressed: what was copied so far is still reported
        try
        {
        var broken = new HashSet<string>();   // source folders that could not be created in the target; nothing below them can be placed
        var inARow = 0;
        void NotCopied(SrcFolder f, int count, string why)
        {
            failed += count; if (count == 0) mismatches++;
            folderStats[f.Id] = (0, 0, count, "Not copied");
            Issue(f.Path, "", "Folder not copied", why);
            Raise(() => FolderChanged?.Invoke(new FolderProgress(f.Path, 0, 0, count, "Not copied")));
        }
        foreach (var f in folders)
        {
            ct.ThrowIfCancellationRequested();
            if (skippedIds.Contains(f.Id) || (f.ParentId != "" && skippedIds.Contains(f.ParentId))) { skippedIds.Add(f.Id); continue; }
            if (f.ParentId != "" && broken.Contains(f.ParentId))
            { broken.Add(f.Id); NotCopied(f, f.Items.Count, $"the folder above it could not be copied, so its {f.Items.Count} items were not copied"); continue; }
            var listFailed = unlisted.Contains(f.Id);
            if (listFailed) { mismatches++; Issue(f.Path, "", "Not listed", "the source folder or its subfolders could not be listed; run again"); }
            try
            {
            string mailId, adminId;
            if (_opt.MergeWellKnown && f.ParentId == "" && wkTargets.TryGetValue(f.WellKnown, out var real)) (mailId, adminId) = real;
            else if (_opt.IncludePim && PimKind(f.Type) != "")
            {
                // an additional calendar or contact folder: created as a real calendar / contact folder (not a mail folder) and found again by name through the import/export API
                try
                {
                    var kind = PimKind(f.Type);
                    string? parentAdmin = null, parentCreated = null;
                    // Graph has no nested calendars: every additional calendar is created beside the others, under the default Calendar
                    if (kind == "calendar" && wkTargets.TryGetValue("calendar", out var calRoot)) parentAdmin = calRoot.AdminId;
                    else if (f.ParentId != "" && map.TryGetValue(f.ParentId, out var pp)) { parentAdmin = pp.AdminId; pimCreated.TryGetValue(f.ParentId, out parentCreated); }
                    else if (wkTargets.TryGetValue(kind == "calendar" ? "calendar" : "contacts", out var dflt)) parentAdmin = dflt.AdminId;
                    else throw new InvalidOperationException($"The target's default {kind} folder was not located.");
                    var made = await EnsurePimFolderAsync(http, tgt, ts, kind, f.Name, parentCreated, parentAdmin);
                    adminId = made.AdminId; mailId = "";
                    pimCreated[f.Id] = made.CreatedId;
                    _log.Info($"folder {f.Path} [{kind}]: " + (made.Existed ? "an existing target folder of the same name is used." : "created in the target."));
                }
                catch (InvalidOperationException ex)
                {
                    _log.Error($"folder {f.Path}: could not create the matching target {PimKind(f.Type)} folder, so its {f.ItemCount} items are not copied. {ex.Message}");
                    failed += f.ItemCount; skippedIds.Add(f.Id);
                    folderStats[f.Id] = (0, 0, f.ItemCount, "Not created");
                    Issue(f.Path, "", "Folder not created", $"the matching target folder could not be created, so its {f.ItemCount} items were not copied");
                    Raise(() => FolderChanged?.Invoke(new FolderProgress(f.Path, 0, 0, f.ItemCount, "Not created")));
                    continue;
                }
            }
            else if (_opt.IncludeOther && (OtherKind(f.Type) != "" || (map.TryGetValue(f.ParentId, out var op) && op.MailId == "")))
            {
                try
                {
                    var parent = map.TryGetValue(f.ParentId, out var pm) ? pm.AdminId : null;
                    adminId = await EnsureTypedFolderAsync(http, tgt, parent, f.Name, f.Type, f.WellKnown); mailId = "";
                    ts.AdminFolders.Add(adminId);
                }
                catch (InvalidOperationException ex)
                {
                    _log.Error($"folder {f.Path}: could not create the matching target folder of type {f.Type}, so its {f.ItemCount} items are not copied. {ex.Message}");
                    failed += f.ItemCount; skippedIds.Add(f.Id);
                    folderStats[f.Id] = (0, 0, f.ItemCount, "Not created");
                    Issue(f.Path, "", "Folder not created", $"the matching target folder could not be created, so its {f.ItemCount} items were not copied");
                    Raise(() => FolderChanged?.Invoke(new FolderProgress(f.Path, 0, 0, f.ItemCount, "Not created")));
                    continue;
                }
            }
            else
            {
                string pMail; string? pAdmin;
                if (f.ParentId != "" && map.TryGetValue(f.ParentId, out var p)) (pMail, pAdmin) = (p.MailId, p.AdminId); else (pMail, pAdmin) = (rootMailId, rootAdminId);
                mailId = await EnsureMailChildAsync(http, tgt, ts, mailKids, pMail, f.Name);
                ts.Folders.Add(mailId);
                adminId = await FindAdminFolderAsync(http, tgt, pAdmin, f.Name);
                ts.AdminFolders.Add(adminId);
            }
            map[f.Id] = (mailId, adminId);
            if (_opt.MergeWellKnown && freshRun && !_opt.AllowNonEmpty && f.ItemCount > 0 && !wkTargets.ContainsValue(map[f.Id]))
            {
                var existingCount = (await ImportExportApi.ListItemsAsync(http, tgt, adminId)).Count;
                if (existingCount > 0) throw new RefusalException($"Target folder for source folder {f.Path} already holds {existingCount} items. Stopped before importing into it. Tick \"add alongside mail that is already there\" on the Options step to continue (command line: --allow-nonempty).");
            }

            var pending = f.Items.Where(i => !journal.IsDone(i.Id)).ToList();
            foreach (var i in f.Items) if (journal.IsDone(i.Id)) _log.Item(f.Path, i.Id, "skipped", "copied by an earlier run");
            // Dedupe: when the target folder already holds mail, skip source items whose internet message id is already there.
            // (An import/export-API item id equals its mail-API message id, which is how the source item's message id is found.)
            if (_opt.Dedupe && pending.Count > 0 && mailId != "")
            {
                var (tst, tj, _) = await http.JsonAsync(tgt, HttpMethod.Get, $"{G}{tgt.Me}/mailFolders/{mailId}?$select=id,totalItemCount");
                var targetHas = tst == 200 && tj.TryGetProperty("totalItemCount", out var tc) && tc.ValueKind == JsonValueKind.Number ? tc.GetInt32() : -1;
                if (targetHas != 0)   // -1 means unknown: check to be safe
                {
                    // Contacts, events and tasks that sit in a mail folder have no internet message id, so the check below cannot recognize them. In container
                    // mode the target folder is one this tool created, so when the journal is gone but the folder already holds items they came from an earlier
                    // run: leave those items out rather than copy them a second time. (Merge mode cannot tell them from the person's own items.)
                    if (!_opt.MergeWellKnown && freshRun)
                    {
                        var loose = pending.Where(i => IsNotAMessage(i.Type)).ToList();
                        if (loose.Count > 0)
                        {
                            foreach (var d in loose) _log.Item(f.Path, d.Id, "skipped", "contact, event or task: cannot be duplicate-checked, and the target folder already holds items from an earlier run");   // not journaled: a later clean run still copies them
                            Issue(f.Path, "", "Not copied again", $"{loose.Count} contacts, events or tasks were left out: they cannot be checked for duplicates and the target folder already holds items");
                            pending = pending.Where(i => !IsNotAMessage(i.Type)).ToList();
                            _log.Warn($"folder {f.Path}: {loose.Count} contacts, events or tasks are not copied again: they cannot be checked for duplicates, and the target folder already holds items from an earlier run.");
                        }
                    }
                    var srcMailId = await resolver.ResolveAsync(f);
                    if (srcMailId == null) _log.Warn($"folder {f.Path}: the target folder holds mail but the source folder could not be located through the mail API, so duplicates cannot be checked.");
                    else
                    {
                        var have = new HashSet<string>();
                        foreach (var m in await http.GetAllAsync(tgt, $"{G}{tgt.Me}/mailFolders/{mailId}/messages?$select=id,internetMessageId&$top=1000"))
                        { var x = Str(m, "internetMessageId"); if (x != "") have.Add(x); }
                        var dup = new HashSet<string>();
                        foreach (var m in await http.GetAllAsync(src, $"{G}{src.Me}/mailFolders/{srcMailId}/messages?$select=id,internetMessageId&$top=1000"))
                        { var id = Str(m, "id"); ss.MessageIds.Add(id); var x = Str(m, "internetMessageId"); if (x != "" && have.Contains(x)) dup.Add(id); }
                        if (dup.Count > 0 && !f.Items.Any(i => dup.Contains(i.Id)))
                        {
                            _log.Warn($"folder {f.Path}: the duplicate check found {dup.Count} matching messages, but none of their ids belong to the folder's listed items, so duplicates cannot be skipped reliably here.");
                            Issue(f.Path, "", "Duplicate check unreliable", "message ids do not match the import/export item ids; mail already in the target may be copied again");
                        }
                        var already1 = pending.Where(i => dup.Contains(i.Id)).ToList();
                        foreach (var d in already1) { journal.MarkDone(d.Id); _log.Item(f.Path, d.Id, "skipped", "already in the target (same internet message id)"); }
                        pending = pending.Where(i => !dup.Contains(i.Id)).ToList();
                        if (already1.Count > 0) _log.Info($"folder {f.Path}: {already1.Count} items already exist in the target (same internet message id) and are skipped.");
                    }
                }
            }
            already += f.Items.Count - pending.Count;
            int fImported = 0, fFailed = 0, fAlready = f.Items.Count - pending.Count;
            void Report(string status)
            {
                // one at a time, with the numbers read inside, so the four import threads cannot deliver an older total after a newer one
                lock (reportLock)
                {
                    Raise(() => FolderChanged?.Invoke(new FolderProgress(f.Path, fImported, fAlready, fFailed, status)));
                    Raise(() => TotalsChanged?.Invoke(new TreeTotals(total, imported + fImported, already, failed + fFailed, mismatches)));
                }
            }
            Report("Copying");
            // Pipeline: one task exports the next batch from the source while four workers import what is already exported. The hand-over channel
            // holds only two items, so memory stays bounded (a batch is capped in bytes) and the export runs ahead of the imports by at most a little.
            using var pipeCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
            var handOver = System.Threading.Channels.Channel.CreateBounded<ExportedItem>(new System.Threading.Channels.BoundedChannelOptions(2) { SingleWriter = true });
            Exception? exportError = null;
            var exporter = Task.Run(async () =>
            {
                try
                {
                    foreach (var batchItems in BatchBySize(pending, 20, MaxBatchBytes))
                    {
                        pipeCts.Token.ThrowIfCancellationRequested();
                        var batch = batchItems.Select(i => i.Id).ToList();
                        if (batch.Any(id => !ss.AdminItemIds.Has(id))) throw new RefusalException("Refusing to export an item that was not listed from the source tree.");
                        var exported = await ImportExportApi.ExportAsync(http, src, batch, _log);
                        var exportedIds = exported.Select(x => x.Id).ToHashSet();
                        var lostIds = batch.Where(id => !exportedIds.Contains(id)).ToList();
                        if (lostIds.Count > 0) _log.Error($"folder {f.Path}: {lostIds.Count} of {batch.Count} items in this batch could not be exported (ids are in the lines above)");
                        Interlocked.Add(ref fFailed, lostIds.Count);
                        foreach (var lost in lostIds) { _log.Item(f.Path, lost, "failed", "could not be exported from the source"); Issue(f.Path, lost, "Export failed", "could not be exported from the source"); }
                        foreach (var item in exported) await handOver.Writer.WriteAsync(item, pipeCts.Token);
                    }
                    handOver.Writer.TryComplete();
                }
                catch (Exception ex) { exportError = ex; handOver.Writer.TryComplete(ex); }
            }, CancellationToken.None);
            try
            {
                // Four imports at a time into the one import session (the measured sweet spot per mailbox).
                await Parallel.ForEachAsync(handOver.Reader.ReadAllAsync(pipeCts.Token), new ParallelOptions { MaxDegreeOfParallelism = ImportParallelism, CancellationToken = ct }, async (item, lct) =>
                {
                    var s = await SessionAsync(null);
                    var (ok, detail, status) = await ImportExportApi.ImportAsync(http, s, adminId, item.Data);
                    if (!ok && status is 401 or 403)   // the import URL expired early: get a new session and try this item once more
                    {
                        s = await SessionAsync(s);
                        (ok, detail, _) = await ImportExportApi.ImportAsync(http, s, adminId, item.Data);
                    }
                    if (ok)
                    {
                        var n = Interlocked.Increment(ref fImported); journal.MarkDone(item.Id);
                        _log.Debug($"imported source item {item.Id} into folder {f.Path}");
                        _log.Item(f.Path, item.Id, "copied");
                        if (n % 5 == 0) Report("Copying");
                        if ((imported + n) % 25 == 0) _log.Info($"  progress: {imported + n} imported, {failed + Volatile.Read(ref fFailed)} failed, in folder {f.Path} ({(DateTime.Now - started).TotalMinutes:0.0} min elapsed)");
                    }
                    else
                    {
                        Interlocked.Increment(ref fFailed);
                        _log.Error($"IMPORT FAILED in folder {f.Path}, source item id {item.Id}: {detail}"); _log.Item(f.Path, item.Id, "failed", $"import: {detail}");
                        Issue(f.Path, item.Id, "Import failed", detail);
                    }
                });
            }
            catch (System.Threading.Channels.ChannelClosedException) when (exportError != null) { /* the exporter failed: its own error is thrown below */ }
            finally
            {
                pipeCts.Cancel();   // lets an exporter that is waiting for a free slot end
                await exporter;
                // what was done so far counts even when the run is stopped part way through this folder
                imported += fImported; failed += fFailed;
                folderStats[f.Id] = (fImported, f.Items.Count - pending.Count, fFailed, ct.IsCancellationRequested ? "Stopped" : fFailed > 0 ? $"{fFailed} failed" : "Done");
            }
            if (exportError != null) System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(exportError).Throw();
            Report(fFailed > 0 ? $"{fFailed} failed" : "Done");
            var line = $"  folder {f.Path} [{(f.WellKnown == "" ? "user" : f.WellKnown)}]: {f.ItemCount} items, {fImported} imported, {f.Items.Count - pending.Count} already done, {fFailed} failed   (running total {imported + failed}/{total - already})";
            if (fFailed > 0) _log.Warn(line); else _log.Info(line);
            inARow = 0;
            }
            catch (Exception ex) when (IsFolderProblem(ex, http))
            {
                _log.Error($"folder {f.Path}: could not be copied: {ex.GetType().Name}: {ex.Message}", ex);
                var reason = $"{ex.GetType().Name}: {GraphHttp.Truncate(ex.Message, 200)}";
                if (!map.ContainsKey(f.Id)) { broken.Add(f.Id); NotCopied(f, f.Items.Count, reason); }
                else
                {
                    // part of the folder may be in: count what was neither copied, already there nor already counted as failed
                    var (copied, done, bad, _) = folderStats.GetValueOrDefault(f.Id);
                    var rest = Math.Max(0, f.Items.Count - copied - done - bad - (folderStats.ContainsKey(f.Id) ? 0 : f.Items.Count(i => journal.IsDone(i.Id))));
                    failed += rest; mismatches++;
                    folderStats[f.Id] = (copied, done, bad + rest, "Not complete");
                    Issue(f.Path, "", "Folder not complete", reason);
                }
                if (++inARow >= MaxFoldersFailingInARow)
                {
                    mismatches++; _log.Error($"{inARow} folders failed one after another, so the copy of this mailbox ends here. What was copied is kept; run again to resume.");
                    Issue("", "", "Copy ended early", $"{inARow} folders failed one after another; run again to resume");
                    break;
                }
            }
        }

        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { stopped = true; _log.Warn("Stopped. What was copied so far is kept and remembered; run again to resume."); }

        // ---- reconcile counts ----
        if (!stopped) Phase(5, "Reconcile: compare item counts per folder", started);
        try
        {
        foreach (var f in folders.Where(x => !stopped && map.ContainsKey(x.Id) && !unlisted.Contains(x.Id)))
        {
            ct.ThrowIfCancellationRequested();
            int targetCount;
            try { targetCount = (await ImportExportApi.ListItemsAsync(http, tgt, map[f.Id].AdminId)).Count; }
            catch (Exception ex) when (IsFolderProblem(ex, http))
            {
                mismatches++; _log.Error($"folder {f.Path}: the target's item count could not be checked: {ex.Message}");
                Issue(f.Path, "", "Counts not checked", $"{ex.GetType().Name}: {GraphHttp.Truncate(ex.Message, 200)}");
                continue;
            }
            targetCounts[f.Id] = targetCount;
            // merge mode can land in folders that already held mail, so the target may hold more than the source, never fewer
            if (_opt.MergeWellKnown && targetCount > f.ItemCount) _log.Info($"folder {f.Path}: the target holds {targetCount - f.ItemCount} more items than the source (mail that was already there).");
            if (_opt.MergeWellKnown ? targetCount < f.ItemCount : targetCount != f.ItemCount) { mismatches++; _log.Error($"MISMATCH folder {f.Path}: source {f.ItemCount}, target {targetCount}"); Issue(f.Path, "", "Item count differs", $"source {f.ItemCount}, target {targetCount}"); if (folderStats.TryGetValue(f.Id, out var fs0)) folderStats[f.Id] = (fs0.Copied, fs0.AlreadyDone, fs0.Failed, "Count differs"); Raise(() => FolderChanged?.Invoke(new FolderProgress(f.Path, targetCount, 0, 0, "Mismatch"))); }
        }
        if (!stopped) _log.Info(mismatches == 0 ? (_opt.MergeWellKnown ? "Every folder holds at least its source's item count." : "Every folder's item count matches.") : $"{mismatches} folders do not match.");
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { stopped = true; }
        catch (Exception ex)
        {
            mismatches++; _log.Error($"The count reconciliation stopped early: {ex.GetType().Name}: {ex.Message}", ex);
            Issue("", "", "Counts not checked", $"{ex.GetType().Name}: {GraphHttp.Truncate(ex.Message, 200)}");
        }

        // ---- field-by-field verification ----
        VerifyOutcome? verification = null;
        if (_opt.Verify && !stopped)
        {
            Phase(6, "Verify: compare every copied message with its source, field by field", started);
            try { verification = await VerifyTreeAsync(http, src, tgt, ss, ts, folders, map, resolver, Issue); }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { stopped = true; }
            catch (Exception ex)
            {
                mismatches++; _log.Error($"The comparison stopped early: {ex.GetType().Name}: {ex.Message}", ex);
                Issue("", "", "Comparison failed", $"{ex.GetType().Name}: {GraphHttp.Truncate(ex.Message, 200)}");
            }
        }
        // ---- the parts that are not in the primary folder tree ----
        var archiveResults = new List<FolderResult>(); var extraBytes = 0L;
        if (_opt.IncludeArchive && !stopped)
        {
            try
            {
                var a = await new ArchiveCopier(http, src, tgt, _cfg, _opt, _log, Issue).CopyAsync(ct);
                archiveResults.AddRange(a.Folders); total += a.Listed; already += a.AlreadyDone; imported += a.Imported; failed += a.Failed; mismatches += a.Mismatches; extraBytes += a.Bytes;
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { stopped = true; }
            catch (Exception ex)
            {
                mismatches++; _log.Error($"The archive was not copied completely: {ex.GetType().Name}: {ex.Message}", ex);
                Issue("Archive", "", "Archive not copied", GraphHttp.Truncate(ex.Message, 200));
            }
        }
        if (_opt.IncludeRules && !stopped)
        {
            try { mismatches += await new RulesCopier(http, src, tgt, _log, Issue).CopyAsync(_opt.MergeWellKnown ? "" : _opt.TargetContainer, ct); }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { stopped = true; }
            catch (Exception ex)
            {
                mismatches++; _log.Error($"Mail rules were not copied: {ex.GetType().Name}: {ex.Message}", ex);
                Issue("Rules", "", "Rules not copied", GraphHttp.Truncate(ex.Message, 200));
            }
        }
        if (resolver.ById + resolver.ByName > 0) _log.Info($"Source mail-API folders located: {resolver.ById} by the same id as the import/export API, {resolver.ByName} by name.");
        _log.Info($"\nDone in {(DateTime.Now - started).TotalMinutes:0.0} min. Imported {imported}, failed {failed}. Throttle responses: {http.Throttles}, network retries: {http.NetworkRetries}. The source mailbox was only read.");

        // per-folder results for the report (folder names are in the report file only, never in a log)
        var results = folders.Select(f =>
        {
            folderStats.TryGetValue(f.Id, out var st);
            var status = folderStats.ContainsKey(f.Id) ? st.Status : skippedIds.Contains(f.Id) ? "Left out" : "Not copied";
            return new FolderResult(f.Path, f.Name, f.WellKnown, f.ItemCount, st.Copied, st.AlreadyDone, st.Failed, targetCounts.TryGetValue(f.Id, out var tc) ? tc : null, status);
        }).Concat(archiveResults).ToList();
        return new TreeOutcome(folders.Count + archiveResults.Count, skipped.Count, total, already, imported, failed, mismatches, verification, folders.Sum(f => f.Items.Sum(i => i.Size)) + extraBytes, results, issues.ToList(), skipped, stopped);
    }

    /// <summary>This many folders failing one after another means something bigger is wrong than one folder.</summary>
    private const int MaxFoldersFailingInARow = 3;

    /// <summary>A failure that belongs to one folder. Stop, safety refusals and sign-in problems are not: they end the mailbox.</summary>
    private static bool IsFolderProblem(Exception ex, GraphHttp http) =>
        !http.Cancel.IsCancellationRequested && ex is not (RefusalException or Microsoft.Identity.Client.MsalException or TimeoutException);

    // ---- source mail-API folders (verification and dedupe) ----

    /// <summary>
    /// Finds the mail-API folder for a source tree folder. Import/export-API item ids turned out to equal mail-API message ids, so the folder id is tried
    /// first; if the mail API does not know it, the folder is found by its name chain. Read-only.
    /// </summary>
    private sealed class MailResolver
    {
        private readonly GraphHttp _http; private readonly TenantSession _src; private readonly SourceScope _ss;
        private readonly Dictionary<string, string?> _byAdminId = new();
        private readonly Dictionary<string, List<JsonElement>> _children = new();
        private List<JsonElement>? _top;
        public int ById { get; private set; }
        public int ByName { get; private set; }
        public MailResolver(GraphHttp http, TenantSession src, SourceScope ss) { _http = http; _src = src; _ss = ss; }

        public async Task<string?> ResolveAsync(SrcFolder f)
        {
            if (_byAdminId.TryGetValue(f.Id, out var cached)) return cached;
            string? result = null;
            _ss.MailFolders.Add(f.Id);   // the id came from the source tree walk
            var (st, j, _) = await _http.JsonAsync(_src, HttpMethod.Get, $"{G}{_src.Me}/mailFolders/{f.Id}?$select=id,displayName");
            if (st == 200 && Str(j, "id") == f.Id) { result = f.Id; ById++; }
            else
            {
                List<JsonElement>? candidates = null;
                if (f.ParentId == "") candidates = _top ??= await _http.GetAllAsync(_src, $"{G}{_src.Me}/mailFolders?$top=100&$select=id,displayName");
                else if (_byAdminId.TryGetValue(f.ParentId, out var parentMail) && parentMail != null)
                {
                    if (!_children.TryGetValue(parentMail, out candidates))
                    {
                        candidates = await _http.GetAllAsync(_src, $"{G}{_src.Me}/mailFolders/{parentMail}/childFolders?$top=100&$select=id,displayName");
                        _children[parentMail] = candidates;
                    }
                }
                var match = candidates?.Where(c => string.Equals(Str(c, "displayName"), f.Name, StringComparison.OrdinalIgnoreCase)).ToList() ?? new List<JsonElement>();
                if (match.Count == 1) { result = Str(match[0], "id"); ByName++; }
            }
            if (result != null) _ss.MailFolders.Add(result);
            _byAdminId[f.Id] = result;
            return result;
        }
    }

    // ---- verification ----

    private static readonly string[] NotMessageClasses = { "IPM.Contact", "IPM.Appointment", "IPM.Task", "IPM.StickyNote", "IPM.Activity", "IPM.DistList" };
    /// <summary>True for an item class the mail API never returns as a message (contacts, events, tasks, notes, journal entries, distribution lists).</summary>
    private static bool IsNotAMessage(string itemType) => NotMessageClasses.Any(c => itemType.Contains(c, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Pairs each source message with its copy (same folder position, same internet message id) and compares them field by field.
    /// Source folders are located through the mail API by their name chain; an empty folder that cannot be located is not an error.
    /// </summary>
    private async Task<VerifyOutcome> VerifyTreeAsync(GraphHttp http, TenantSession src, TenantSession tgt, SourceScope ss, TargetScope ts,
        List<SrcFolder> folders, Dictionary<string, (string MailId, string AdminId)> map, MailResolver resolver, Action<string, string, string, string> issue)
    {
        var pairs = new List<(string Key, string SrcId, string DstId)>(); var unpaired = 0;

        var pimFolders = folders.Where(x => map.TryGetValue(x.Id, out var m) && m.MailId == "").ToList();
        if (pimFolders.Count > 0) _log.Info($"{pimFolders.Count} contacts, calendar, task, note or journal folders ({pimFolders.Sum(x => x.ItemCount)} items) are counted and reconciled but not yet compared field by field.");
        foreach (var f in folders.Where(x => map.TryGetValue(x.Id, out var m) && m.MailId != ""))
        {
            http.Cancel.ThrowIfCancellationRequested();
            // A mail folder can also hold contacts, events and tasks (Deleted Items often does). They are copied and counted, but the mail API does not
            // list them as messages, so they cannot be compared field by field and must not be reported as missing copies.
            var comparable = f.Items.Count(i => !IsNotAMessage(i.Type));
            var notMessages = f.Items.Count - comparable;
            if (notMessages > 0) _log.Info($"verify: folder {f.Path} holds {notMessages} contacts, events or tasks among its mail; they are counted and reconciled, not compared field by field.");
            var srcMailId = comparable == 0 ? null : await resolver.ResolveAsync(f);
            if (srcMailId == null)
            {
                if (comparable > 0) { unpaired += comparable; _log.Error($"VERIFY: could not locate source folder {f.Path} through the mail API; its {comparable} items were not compared."); issue(f.Path, "", "Not compared", $"the source folder could not be located through the mail API; its {comparable} items were not compared"); }
                else _log.Debug($"verify: folder {f.Path} has no messages to compare");
                continue;
            }

            var srcByMsgId = new Dictionary<string, string>();
            foreach (var m in await http.GetAllAsync(src, $"{G}{src.Me}/mailFolders/{srcMailId}/messages?$select=id,internetMessageId&$top=1000"))
            {
                var id = Str(m, "id"); ss.MessageIds.Add(id);
                var imid = Str(m, "internetMessageId"); if (imid != "") srcByMsgId.TryAdd(imid, id);
            }
            var n = 0; var extras = 0;
            foreach (var m in await http.GetAllAsync(tgt, $"{G}{tgt.Me}/mailFolders/{map[f.Id].MailId}/messages?$select=id,internetMessageId&$top=1000"))
            {
                var id = Str(m, "id"); ts.Messages.Add(id);
                var imid = Str(m, "internetMessageId");
                if (imid != "" && srcByMsgId.TryGetValue(imid, out var sid)) pairs.Add(($"folder {f.Path} item {++n}", sid, id));
                else extras++;
            }
            // Every source item must have a copy. Extra target messages are an error in container mode (the folder is ours alone)
            // and expected in merge mode (mail that was already in the real folder).
            var missing = Math.Max(0, comparable - n);
            if (missing > 0) { unpaired += missing; _log.Error($"VERIFY: folder {f.Path}: {missing} source messages have no matching copy in the target."); issue(f.Path, "", "No matching copy", $"{missing} source messages have no matching copy in the target"); }
            if (extras > 0)
            {
                if (_opt.MergeWellKnown) _log.Info($"verify: folder {f.Path} also holds {extras} target messages that are not from the source (already there); not compared.");
                else { unpaired += extras; _log.Warn($"VERIFY: folder {f.Path}: {extras} target messages could not be paired with a source message."); issue(f.Path, "", "Not compared", $"{extras} target messages could not be paired with a source message"); }
            }
        }
        _log.Info($"{pairs.Count} messages paired across {folders.Count(f => f.ItemCount > 0)} folders; {unpaired} could not be paired.");
        return await new FidelityVerifier(http, src, tgt, _log).CompareAsync(pairs, unpaired, (done, all) => Raise(() => VerifyProgress?.Invoke(done, all)));
    }

    // ---- source tree ----

    private async Task<List<SrcFolder>> EnumerateAsync(GraphHttp http, TenantSession s, SourceScope ss, List<string> skipped, HashSet<string> unlisted)
    {
        int byDate = 0, bySize = 0, failedInARow = 0;
        var result = new List<SrcFolder>(); var seen = new HashSet<string>(); var types = new SortedSet<string>(); var pimKeys = new SortedSet<string>();
        var rootUrl = $"{G}/admin/exchange/mailboxes/{s.MailboxId}/folders?$top=100";
        var topLevel = await http.GetAllAsync(s, rootUrl);
        // If the top-level listing also returns nested folders, leave those to the child walk so parents come first.
        var topIds = topLevel.Select(f => Str(f, "id")).ToHashSet();
        var roots = topLevel.Where(f => !topIds.Contains(Str(f, "parentFolderId"))).ToList();
        _log.Info($"Top-level listing returned {topLevel.Count} folders ({roots.Count} at the top).");

        async Task WalkAsync(List<JsonElement> level, string parentId, string parentPath, string label)
        {
            var n = 0;
            foreach (var f in level)
            {
                var id = Str(f, "id"); if (id == "" || !seen.Add(id)) continue;
                var path = parentPath == "" ? $"{++n}" : $"{parentPath}.{++n}";
                var wk = Str(f, "wellKnownName"); var type = Str(f, "type");
                if (type != "") types.Add(type);
                if (wk != "" && SkipWellKnown.Contains(wk)) { skipped.Add($"{path} ({wk}): system folder"); continue; }
                if (parentPath == "" && _opt.ExcludeFolderNames.Contains(Str(f, "displayName")))
                { skipped.Add($"{path} ({(wk == "" ? "user" : wk)}): left out by name"); continue; }
                var defaultPim = _opt.IncludePim && parentPath == "" && (string.Equals(wk, "contacts", StringComparison.OrdinalIgnoreCase) || string.Equals(wk, "calendar", StringComparison.OrdinalIgnoreCase));
                if (parentPath == "" && !defaultPim && ((wk != "" && _opt.ExcludeWellKnown.Contains(wk)) || (wk == "" && _opt.ExcludeUserFolders)))
                { skipped.Add($"{path} ({(wk == "" ? "user" : wk)}): left out by your folder choice"); continue; }
                var extraPim = _opt.IncludePim && _opt.ExtraPim && !defaultPim && PimKind(type) != "";   // an additional calendar or contact folder
                if (extraPim && _opt.LeaveOutPimNames.Contains(Str(f, "displayName")))
                { skipped.Add($"{path} ({PimKind(type)}): left out by your list of calendars and contact folders to leave out"); continue; }
                var other = _opt.IncludeOther && OtherKind(type) != "";
                if (!defaultPim && !extraPim && !other && type != "" && NonMailTypeHints.Any(h => type.Contains(h, StringComparison.OrdinalIgnoreCase)))
                {
                    // Not copied yet (M3), but listed read-only so a scan shows what is there: item counts and types, never content.
                    ss.TreeFolders.Add(id);
                    string what;
                    try
                    {
                        var listed = await ImportExportApi.ListItemsAsync(http, s, id);
                        what = $"{listed.Count} items" + (listed.Count == 0 ? "" : " (" + string.Join(", ", listed.GroupBy(i => i.Type).Select(g => $"{g.Key} x{g.Count()}")) + ")");
                        foreach (var k in listed.Take(1)) pimKeys.Add(k.Keys);
                    }
                    catch (Exception ex) { what = $"could not be listed ({ex.GetType().Name})"; }
                    skipped.Add($"{path} ({(wk == "" ? "user" : wk)}): type '{type}' is not copied ({(type.Contains(".Birthday", StringComparison.OrdinalIgnoreCase) ? "Outlook generates it from contact birthdays" : "tasks, notes and journal need --include-other; calendars and contacts need --include-pim") }); {what}");
                    continue;
                }

                ss.TreeFolders.Add(id);
                List<AdminItem> items;
                try { items = await ImportExportApi.ListItemsAsync(http, s, id); failedInARow = 0; }
                catch (Exception ex) when (IsFolderProblem(ex, http) && ++failedInARow < MaxFoldersFailingInARow)
                {
                    _log.Error($"folder {path}: its items could not be listed, so they are not copied this time: {ex.Message}");
                    unlisted.Add(id); items = new();
                }
                if (defaultPim || extraPim) _log.Info($"folder {path} [{type}{(defaultPim ? ", default" : ", additional")}]: {items.Count} items");   // position, type and count only; never the name
                if (!defaultPim && !extraPim && !other) items = ApplyItemFilters(items, ref byDate, ref bySize);
                result.Add(new SrcFolder(id, parentId, Str(f, "displayName"), wk, path, items.Count, items, type));

                var hasCount = f.TryGetProperty("childFolderCount", out var cc) && cc.ValueKind == JsonValueKind.Number;
                if (hasCount && cc.GetInt32() == 0) continue;
                List<JsonElement> kids;
                try { kids = await http.GetAllAsync(s, $"{G}/admin/exchange/mailboxes/{s.MailboxId}/folders/{id}/childFolders?$top=100"); }
                catch (Exception ex) when (IsFolderProblem(ex, http) && ++failedInARow < MaxFoldersFailingInARow)
                {
                    _log.Error($"folder {path}: its subfolders could not be listed, so they are not copied this time: {ex.Message}");
                    unlisted.Add(id); continue;
                }
                await WalkAsync(kids, id, path, label);
            }
        }
        await WalkAsync(roots, "", "", "");
        if (byDate > 0 || bySize > 0) _log.Info($"Your filters left out {byDate} items by date and {bySize} by size.");
        _log.Info("Folder type values seen: " + (types.Count == 0 ? "(none reported)" : string.Join(", ", types)));
        // discovery: what the import/export API reports about an item (property names only), so features can rely on facts
        var mailKeys = result.SelectMany(f => f.Items).Select(i => i.Keys).Distinct().ToList();
        _log.Info("Item properties the API reports (mail): " + (mailKeys.Count == 0 ? "(no items)" : string.Join(" | ", mailKeys)));
        if (pimKeys.Count > 0) _log.Info("Item properties the API reports (contacts/calendar/other): " + string.Join(" | ", pimKeys));
        return result;
    }

    /// <summary>Applies the date and size filters. An item whose date cannot be read is kept, never dropped silently.</summary>
    private List<AdminItem> ApplyItemFilters(List<AdminItem> items, ref int byDate, ref int bySize)
    {
        if (_opt.CreatedOnOrAfter == null && _opt.MaxItemBytes <= 0) return items;
        var kept = new List<AdminItem>(items.Count);
        foreach (var i in items)
        {
            if (_opt.CreatedOnOrAfter is { } since && System.DateTimeOffset.TryParse(i.Created, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AssumeUniversal, out var made) && made.UtcDateTime < since)
            { byDate++; continue; }
            if (_opt.MaxItemBytes > 0 && i.Size > _opt.MaxItemBytes) { bySize++; continue; }
            kept.Add(i);
        }
        return kept;
    }

    // ---- target folders ----

    /// <summary>A real, well-known target folder by its Graph name (inbox, sentitems, msgfolderroot...): its mail-API id and current item count.</summary>
    private static async Task<(string Id, int Count)?> GetWellKnownAsync(GraphHttp http, TenantSession t, string name)
    {
        var (status, json, body) = await http.JsonAsync(t, HttpMethod.Get, $"{G}{t.Me}/mailFolders/{name}?$select=id,totalItemCount");
        if (status == 404) return null;
        if (status != 200) throw new InvalidOperationException($"Could not locate the target's {name} folder ({status}): {GraphHttp.Truncate(body, 200)}");
        return (Str(json, "id"), json.TryGetProperty("totalItemCount", out var c) && c.ValueKind == JsonValueKind.Number ? c.GetInt32() : 0);
    }

    /// <summary>"task", "note" or "journal" for the folder types IPF.Task, IPF.StickyNote and IPF.Journal; empty for anything else.</summary>
    internal static string OtherKind(string type) =>
        type.StartsWith("IPF.Task", StringComparison.OrdinalIgnoreCase) ? "task" : type.StartsWith("IPF.StickyNote", StringComparison.OrdinalIgnoreCase) ? "note"
        : type.StartsWith("IPF.Journal", StringComparison.OrdinalIgnoreCase) ? "journal" : "";

    /// <summary>The target folder for a tasks, notes or journal folder: the same system folder, else the same name under the same parent, else a new one of the same type.</summary>
    private async Task<string> EnsureTypedFolderAsync(GraphHttp http, TenantSession t, string? parentAdminId, string name, string type, string wellKnown)
    {
        var root = $"{G}/admin/exchange/mailboxes/{t.MailboxId}/folders";
        var url = parentAdminId == null ? root + "?$top=100" : $"{root}/{parentAdminId}/childFolders?$top=100";
        var kids = await http.GetAllAsync(t, url);
        var match = wellKnown == "" ? new List<JsonElement>() : kids.Where(k => string.Equals(Str(k, "wellKnownName"), wellKnown, StringComparison.OrdinalIgnoreCase)).ToList();
        if (match.Count != 1) match = kids.Where(k => string.Equals(Str(k, "displayName"), name, StringComparison.OrdinalIgnoreCase)).ToList();
        if (match.Count > 1) throw new InvalidOperationException("More than one target folder has this name; cannot tell which to use.");
        if (match.Count == 1) return Str(match[0], "id");
        var (status, json, body) = await http.JsonAsync(t, HttpMethod.Post, parentAdminId == null ? root : $"{root}/{parentAdminId}/childFolders", new { displayName = name, type });
        if (status is not (200 or 201))
            throw new InvalidOperationException($"HTTP {status}" + (status == 403 ? ": the target app needs the MailboxFolder.ReadWrite.All application permission, with admin consent." : $": {GraphHttp.Truncate(body, 200)}"));
        _adminKids.Remove(parentAdminId ?? "");
        return Str(json, "id");
    }

    /// <summary>"calendar" or "contact" for an import/export folder type such as IPF.Appointment or IPF.Contact; empty for anything else (mail, tasks, notes, journal).</summary>
    private static string PimKind(string type) =>
        type.Contains(".Birthday", StringComparison.OrdinalIgnoreCase) ? ""   // Outlook builds the Birthdays calendar from contact birthdays; copying it would create a duplicate
        : type.Contains("Appointment", StringComparison.OrdinalIgnoreCase) ? "calendar" : type.Contains("Contact", StringComparison.OrdinalIgnoreCase) ? "contact" : "";

    /// <summary>
    /// Finds or creates an additional calendar (a Graph calendar) or contact folder in the target, then finds it through the import/export API.
    /// A same-named one that already exists is reused, so a re-run never creates a duplicate. Needs the Calendars.ReadWrite / Contacts.ReadWrite permission.
    /// </summary>
    private async Task<(string AdminId, string CreatedId, bool Existed)> EnsurePimFolderAsync(GraphHttp http, TenantSession t, TargetScope ts, string kind, string name, string? parentCreatedId, string? parentAdminId)
    {
        string listUrl, createUrl, nameProp;
        if (kind == "calendar") { listUrl = $"{G}{t.Me}/calendars?$top=100&$select=id,name"; createUrl = $"{G}{t.Me}/calendars"; nameProp = "name"; }
        else if (parentCreatedId == null) { listUrl = $"{G}{t.Me}/contactFolders?$top=100&$select=id,displayName"; createUrl = $"{G}{t.Me}/contactFolders"; nameProp = "displayName"; }
        else { listUrl = $"{G}{t.Me}/contactFolders/{parentCreatedId}/childFolders?$top=100&$select=id,displayName"; createUrl = $"{G}{t.Me}/contactFolders/{parentCreatedId}/childFolders"; nameProp = "displayName"; }

        var found = (await http.GetAllAsync(t, listUrl)).Where(x => string.Equals(Str(x, nameProp), name, StringComparison.OrdinalIgnoreCase)).ToList();
        if (found.Count > 1) throw new InvalidOperationException("More than one target folder has this name; cannot tell which to use.");
        string id; var existed = found.Count == 1;
        if (existed) id = Str(found[0], "id");
        else
        {
            int st; JsonElement json; string body;
            try { (st, json, body) = await http.JsonAsync(t, HttpMethod.Post, createUrl, kind == "calendar" ? new { name } : new { displayName = name }, idempotent: false); }
            catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or IOException && !http.Cancel.IsCancellationRequested) { (st, json, body) = (0, default, $"no answer ({ex.GetType().Name})"); }
            if (st is not (200 or 201) && st != 403)   // the create may have gone through anyway: use the folder if it is there now
            {
                var now = (await http.GetAllAsync(t, listUrl)).Where(x => string.Equals(Str(x, nameProp), name, StringComparison.OrdinalIgnoreCase)).ToList();
                if (now.Count == 1) (st, json) = (201, now[0]);
            }
            if (st is not (200 or 201))
                throw new InvalidOperationException($"HTTP {st}" + (st == 403 ? $": the target app needs the {(kind == "calendar" ? "Calendars.ReadWrite" : "Contacts.ReadWrite")} application permission, with admin consent." : $": {GraphHttp.Truncate(body, 200)}"));
            id = Str(json, "id");
        }
        ts.Folders.Add(id);
        var adminId = await FindAdminFolderAsync(http, t, parentAdminId, name);
        ts.AdminFolders.Add(adminId);
        return (adminId, id, existed);
    }

    /// <summary>The import/export-API id of a top-level well-known folder, found by its wellKnownName.</summary>
    private static async Task<string> FindAdminWellKnownAsync(GraphHttp http, TenantSession t, string wellKnown)
    {
        var all = await http.GetAllAsync(t, $"{G}/admin/exchange/mailboxes/{t.MailboxId}/folders?$top=100");
        var match = all.Where(f => string.Equals(Str(f, "wellKnownName"), wellKnown, StringComparison.OrdinalIgnoreCase)).ToList();
        if (match.Count != 1) throw new InvalidOperationException($"The import/export API shows {match.Count} target folders with the well-known name '{wellKnown}' (need exactly 1).");
        return Str(match[0], "id");
    }

    private async Task<string> EnsureMailChildAsync(GraphHttp http, TenantSession t, TargetScope ts, Dictionary<string, Dictionary<string, string>> cache, string parentMailId, string name)
    {
        if (!cache.TryGetValue(parentMailId, out var kids))
        {
            kids = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var k in await http.GetAllAsync(t, $"{G}{t.Me}/mailFolders/{parentMailId}/childFolders?$top=100&$select=id,displayName"))
                kids[Str(k, "displayName")] = Str(k, "id");
            cache[parentMailId] = kids;
        }
        if (kids.TryGetValue(name, out var existing)) return existing;
        var (status, json, body) = await http.JsonAsync(t, HttpMethod.Post, $"{G}{t.Me}/mailFolders/{parentMailId}/childFolders", new { displayName = name });
        if (status == 409)   // already exists (for example a create that was retried): read the list again and use that folder
        {
            foreach (var k in await http.GetAllAsync(t, $"{G}{t.Me}/mailFolders/{parentMailId}/childFolders?$top=100&$select=id,displayName"))
                kids[Str(k, "displayName")] = Str(k, "id");
            if (kids.TryGetValue(name, out var found)) return found;
        }
        if (status != 201) throw new InvalidOperationException($"Could not create a target folder ({status}): {GraphHttp.Truncate(body, 200)}");
        var id = Str(json, "id"); kids[name] = id; return id;
    }

    private readonly Dictionary<string, List<JsonElement>> _adminKids = new();   // target parent (admin id, or "" for the top) -> its children as last listed

    /// <summary>Finds a folder's import/export-API id by name under a parent (null = top level). Retries, because new folders can take a moment to appear.</summary>
    private async Task<string> FindAdminFolderAsync(GraphHttp http, TenantSession t, string? parentAdminId, string name)
    {
        var url = parentAdminId == null
            ? $"{G}/admin/exchange/mailboxes/{t.MailboxId}/folders?$top=100"
            : $"{G}/admin/exchange/mailboxes/{t.MailboxId}/folders/{parentAdminId}/childFolders?$top=100";
        var key = parentAdminId ?? "";
        for (var attempt = 0; attempt < 6; attempt++)
        {
            // The first look uses the list already read for this parent (a tree of 200 folders would otherwise list its parents hundreds of times);
            // a miss, or a new folder that is not visible yet, reads the list again.
            List<JsonElement> kids;
            if (attempt == 0 && _adminKids.TryGetValue(key, out var cached)) kids = cached;
            else _adminKids[key] = kids = await http.GetAllAsync(t, url);
            var match = kids.Where(f => string.Equals(Str(f, "displayName"), name, StringComparison.OrdinalIgnoreCase)).ToList();
            if (match.Count == 1) return Str(match[0], "id");
            if (match.Count > 1) throw new InvalidOperationException("More than one target folder has the same name under one parent. Stopping.");
            if (attempt > 0) await Task.Delay(2000, http.Cancel);
        }
        throw new InvalidOperationException("A target folder is not visible through the import/export API yet. Try resuming in a minute.");
    }

    private static string Str(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";

    private void Phase(int n, string name, DateTime started)
    {
        _log.Info($"\n=== [{n}/6] {name}   (elapsed {(DateTime.Now - started).TotalMinutes:0.0} min)");
        Raise(() => PhaseChanged?.Invoke($"[{n}/6] {name}"));
        Raise(() => PhaseStep?.Invoke(n));
    }

    private static async Task<JsonElement> VerifyIdentityAsync(GraphHttp http, TenantSession s)
    {
        var (status, json, _) = await http.JsonAsync(s, HttpMethod.Get, $"{G}{s.Me}?$select={ProtectedCheck.Select}");
        if (status != 200) throw new InvalidOperationException($"The {s.Role} sign-in check failed ({status}).");
        if (!string.Equals(json.GetProperty("userPrincipalName").GetString(), s.Upn, StringComparison.OrdinalIgnoreCase))
            throw new RefusalException($"The {s.Role} is signed in as a different account than configured. Stopping.");
        return json;
    }
}
